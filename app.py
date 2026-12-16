import gc
import io
import re
import sqlite3
from urllib.parse import quote, urljoin
import zipfile
import openpyxl
import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup
from curl_cffi import requests as cffi_requests

# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Global Chemical Regulatory Database", layout="wide")
st.title("🧪 Global Chemical & Regulatory Substance Database")

# --- PRESET OFFICIAL REGULATORY SOURCES ---
PRESET_SOURCES = {
    "EU REACH SVHC Candidate List": "https://echa.europa.eu/candidate-list-table",
    "EU REACH Authorisation List (Annex XIV)": "https://echa.europa.eu/authorisation-list",
    "EU REACH Restriction List (Annex XVII)": "https://echa.europa.eu/substances-restricted-under-reach",
    "EU POPs Regulation List": "https://echa.europa.eu/list-of-substances-subject-to-pops-regulation",
    "US EPA TSCA Inventory (Auto-ZIP)": "https://www.epa.gov/tsca-inventory/how-access-tsca-inventory",
    "California Prop 65 List (Auto-Excel)": "https://oehha.ca.gov/proposition-65/proposition-65-list",
}


# --- DATABASE SETUP (Optimized SQLite for 1M+ Rows) ---
@st.cache_resource
def get_connection():
    conn = sqlite3.connect("chemicals.db", check_same_thread=False)
    conn.execute("PRAGMA journal_mode = WAL;")
    conn.execute("PRAGMA synchronous = NORMAL;")
    conn.execute("PRAGMA cache_size = -64000;")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS substances (
            cas_number TEXT,
            chemical_name TEXT,
            status_or_limit TEXT,
            source_url TEXT,
            last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            PRIMARY KEY (cas_number, source_url)
        )
    """)
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_chem_name ON substances(chemical_name);"
    )
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_cas ON substances(cas_number);"
    )
    conn.commit()
    return conn


conn = get_connection()


# --- HELPER FUNCTIONS ---
def detect_columns(headers):
    """Finds CAS, Name, and Status column positions from header row."""
    clean_headers = [
        str(h).strip().lower() if h is not None else "" for h in headers
    ]
    cas_idx = next(
        (i for i, c in enumerate(clean_headers) if "cas" in c), None
    )
    name_idx = next(
        (
            i
            for i, c in enumerate(clean_headers)
            if any(
                k in c
                for k in [
                    "name",
                    "substance",
                    "chemical",
                    "description",
                    "ident",
                ]
            )
        ),
        None,
    )
    status_idx = next(
        (
            i
            for i, c in enumerate(clean_headers)
            if any(
                k in c
                for k in [
                    "status",
                    "limit",
                    "reason",
                    "category",
                    "list",
                    "ec",
                    "entry",
                    "group",
                    "activity",
                    "flag",
                    "type",
                    "toxicity",
                ]
            )
        ),
        None,
    )
    return cas_idx, name_idx, status_idx


def bulk_upsert_batch(cursor, batch):
    """Inserts or updates up to 50,000 rows in a single fast transaction."""
    cursor.executemany(
        """
        INSERT INTO substances (cas_number, chemical_name, status_or_limit, source_url, last_updated)
        VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(cas_number, source_url) DO UPDATE SET
            chemical_name=excluded.chemical_name,
            status_or_limit=excluded.status_or_limit,
            last_updated=CURRENT_TIMESTAMP
    """,
        batch,
    )


def ingest_dataframe(df, source_label):
    """Validates and bulk-inserts any pandas DataFrame into SQLite."""
    cas_idx, name_idx, status_idx = detect_columns(df.columns)
    if cas_idx is None or name_idx is None:
        return (
            False,
            f"Found columns {list(df.columns)}, but need 'CAS' and 'Substance/Chemical Name'.",
        )

    cursor = conn.cursor()
    batch = []
    for row in df.itertuples(index=False):
        cas = str(row[cas_idx]).strip()
        name = str(row[name_idx]).strip()
        status = (
            str(row[status_idx]).strip() if status_idx is not None else "Listed"
        )
        if cas and cas.lower() not in ("nan", "none", "", "-"):
            batch.append((cas, name, status, source_label))

    if not batch:
        return False, "No valid CAS numbers found in the extracted data."

    bulk_upsert_batch(cursor, batch)
    conn.commit()
    return True, f"Successfully synced {len(batch):,} substances."


def process_zip_bytes(zip_bytes, source_label, progress_bar=None, status_text=None):
    """Automatically opens a .zip archive in memory and imports the largest CSV/Excel inside."""
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        data_files = [
            f
            for f in zf.infolist()
            if not f.is_dir()
            and f.filename.lower().endswith((".csv", ".xlsx", ".xls"))
        ]
        if not data_files:
            return False, "No .csv or .xlsx files found inside the .zip archive."

        target_file = max(data_files, key=lambda f: f.file_size)
        if status_text:
            status_text.text(f"Extracting {target_file.filename} from ZIP...")

        with zf.open(target_file) as extracted_stream:
            if target_file.filename.lower().endswith(".csv"):
                return stream_csv_to_db(
                    extracted_stream,
                    source_label,
                    progress_bar,
                    status_text,
                )
            else:
                return stream_excel_to_db(
                    io.BytesIO(extracted_stream.read()),
                    source_label,
                    progress_bar,
                    status_text,
                )


class SimpleResponse:
    """Unified wrapper for direct and relayed HTTP responses."""
    def __init__(self, content, text, headers=None, status_code=200):
        self.content = content
        self.text = text
        self.headers = headers or {}
        self.status_code = status_code


def smart_get(url):
    """
    3-tier fetcher that automatically opens protected websites:
    1. Chrome TLS fingerprint (direct)
    2. Public CORS/Web Proxy Relays (bypasses ECHA/Gov datacenter IP blocks)
    3. Headless Jina Reader (renders JavaScript-heavy portals)
    """
    headers = {
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
        "Referer": "https://www.google.com/",
    }

    # Tier 1: Direct Chrome TLS impersonation
    try:
        resp = cffi_requests.get(
            url, impersonate="chrome", headers=headers, timeout=25
        )
        if resp.status_code == 200 and len(resp.content) > 300:
            return SimpleResponse(resp.content, resp.text, resp.headers, 200)
    except Exception:
        pass

    # Tier 2: Public web relays to bypass cloud IP 403 blocks
    encoded_url = quote(url, safe="")
    relay_endpoints = [
        f"https://api.allorigins.win/raw?url={encoded_url}",
        f"https://corsproxy.io/?{encoded_url}",
        f"https://api.codetabs.com/v1/proxy?quest={encoded_url}",
    ]
    for relay in relay_endpoints:
        try:
            r = requests.get(relay, timeout=30)
            if r.status_code == 200 and len(r.content) > 300:
                return SimpleResponse(r.content, r.text, r.headers, 200)
        except Exception:
            continue

    # Tier 3: Headless browser renderer (converts JS-rendered pages to clean text/tables)
    try:
        jina_url = f"https://r.jina.ai/{url}"
        r = requests.get(
            jina_url,
            headers={"Accept": "text/plain", "X-Return-Format": "markdown"},
            timeout=35,
        )
        if r.status_code == 200 and len(r.text) > 300:
            return SimpleResponse(
                r.content, r.text, {"Content-Type": "text/markdown"}, 200
            )
    except Exception:
        pass

    raise RuntimeError(
        "All automated access routes were blocked by the target website."
    )


def extract_cas_from_text(text, source_label):
    """Universal parser: extracts CAS numbers and chemical names from Markdown tables, JSON, or raw portal text."""
    batch = []
    seen = set()

    # Pattern A: Markdown pipe tables
    for line in text.splitlines():
        if "|" in line:
            cells = [c.strip() for c in line.split("|") if c.strip()]
            cas_match = next(
                (c for c in cells if re.fullmatch(r"\d{2,7}-\d{2}-\d", c)),
                None,
            )
            if cas_match and cas_match not in seen:
                name_candidates = [
                    c
                    for c in cells
                    if c != cas_match
                    and not re.fullmatch(r"\d{3}-\d{3}-\d", c)
                    and len(c) > 2
                    and not c.startswith("---")
                ]
                if name_candidates:
                    name = max(name_candidates, key=len)[:200]
                    seen.add(cas_match)
                    batch.append(
                        (cas_match, name, "Synced from Portal", source_label)
                    )

    # Pattern B: JSON or inline text CAS pairs
    if not batch:
        matches = re.findall(
            r'"([^"]{3,140})"\s*[,:]\s*"(\d{2,7}-\d{2}-\d)"|(\d{2,7}-\d{2}-\d)\s+([A-Za-z0-9\(\)\[\]\-\s,]{4,120})',
            text,
        )
        for m in matches:
            if m[1]:
                name, cas = m[0].strip(), m[1].strip()
            else:
                cas, name = m[2].strip(), m[3].strip()
            if cas not in seen and len(name) > 2:
                seen.add(cas)
                batch.append((cas, name, "Synced from Portal", source_label))

    if not batch:
        return False, "No structured tables or CAS records found on this page."

    cursor = conn.cursor()
    bulk_upsert_batch(cursor, batch)
    conn.commit()
    return True, f"Successfully extracted {len(batch):
