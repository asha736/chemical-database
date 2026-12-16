import gc
import glob
import io
import os
import re
import sqlite3
from urllib.parse import quote, urljoin
import zipfile
import openpyxl
import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup

# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Global Chemical Regulatory Database", layout="wide")
st.title("🧪 Global Chemical & Regulatory Substance Database")

# --- ALL PUBLICLY AVAILABLE GLOBAL REGULATORY SOURCES ---
PRESET_SOURCES = {
    # North America
    "US EPA TSCA Inventory (86,700+ Chemicals)": "https://www.epa.gov/tsca-inventory/how-access-tsca-inventory",
    "California Prop 65 List (Direct CSV)": "https://oehha.ca.gov/sites/default/files/media/2025-01/p65chemicalslist.csv",
    "California Prop 65 List (Direct Excel)": "https://oehha.ca.gov/sites/default/files/media/downloads/proposition-65//p65chemicalslist.xlsx",
    "Canada Domestic Substances List (DSL)": "https://pollution-waste.canada.ca/substances-search/Substance?lang=en",
    # European Union (ECHA & EU Open Data Mirrors)
    "EU REACH SVHC Candidate List (EU Open Data)": "https://data.europa.eu/api/hub/search/datasets/candidate-list-of-substances-of-very-high-concern-for-authorisation",
    "EU REACH SVHC Candidate List (ECHA Package)": "https://echa.europa.eu/candidate-list-package",
    "EU REACH SVHC Candidate List (ECHA Table)": "https://echa.europa.eu/candidate-list-table",
    "EU REACH Authorisation List (Annex XIV)": "https://data.europa.eu/api/hub/search/datasets/authorisation-list",
    "EU REACH Restriction List (Annex XVII)": "https://echa.europa.eu/substances-restricted-under-reach",
    "EU POPs Regulation List (Annex I)": "https://echa.europa.eu/list-of-substances-subject-to-pops-regulation",
    # Asia-Pacific
    "Australia AIIC Industrial Chemicals Inventory": "https://www.industrialchemicals.gov.au/search-inventory",
    "Japan NITE-CHRIP Chemical Risk Information": "https://www.nite.go.jp/en/chem/chrip/chrip_search/srhInput",
    "Korea K-REACH / NCIS Chemical Information": "https://ncis.nier.go.kr/en/main.do",
}

CAS_REGEX = re.compile(r"^\d{2,7}-\d{2}-\d$")


def reset_db_files():
    """Deletes corrupted SQLite database and WAL/SHM journal files."""
    for f in glob.glob("chemicals.db*"):
        try:
            os.remove(f)
        except OSError:
            pass


# --- DATABASE SETUP (Auto-heals malformed DB & upgrades old schema) ---
def init_and_migrate_db():
    for _ in range(2):
        try:
            conn = sqlite3.connect("chemicals.db", check_same_thread=False)
            conn.execute("PRAGMA journal_mode = WAL;")
            conn.execute("PRAGMA synchronous = NORMAL;")
            conn.execute("PRAGMA cache_size = -64000;")

            integrity = conn.execute("PRAGMA integrity_check;").fetchone()[0]
            if integrity.lower() != "ok":
                conn.close()
                reset_db_files()
                continue

            table_info = conn.execute("PRAGMA table_info(substances)").fetchall()
            pk_cols = [row[1] for row in table_info if row[5] > 0]

            if table_info and pk_cols != ["cas_number", "source_url"]:
                conn.execute("DROP TABLE IF EXISTS substances_new")
                conn.execute("""
                    CREATE TABLE substances_new (
                        cas_number TEXT,
                        chemical_name TEXT,
                        status_or_limit TEXT,
                        source_url TEXT,
                        last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                        PRIMARY KEY (cas_number, source_url)
                    )
                """)
                conn.execute("""
                    INSERT OR IGNORE INTO substances_new (cas_number, chemical_name, status_or_limit, source_url, last_updated)
                    SELECT cas_number, chemical_name, status_or_limit, COALESCE(source_url, 'Legacy'), last_updated
                    FROM substances
                """)
                conn.execute("DROP TABLE substances")
                conn.execute("ALTER TABLE substances_new RENAME TO substances")
            else:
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

            conn.execute("CREATE INDEX IF NOT EXISTS idx_chem_name ON substances(chemical_name);")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_cas ON substances(cas_number);")
            conn.commit()
            return conn
        except sqlite3.DatabaseError:
            try:
                conn.close()
            except Exception:
                pass
            reset_db_files()

    conn = sqlite3.connect("chemicals.db", check_same_thread=False)
    conn.execute("""
        CREATE TABLE substances (
            cas_number TEXT,
            chemical_name TEXT,
            status_or_limit TEXT,
            source_url TEXT,
            last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            PRIMARY KEY (cas_number, source_url)
        )
    """)
    conn.execute("CREATE INDEX idx_chem_name ON substances(chemical_name);")
    conn.execute("CREATE INDEX idx_cas ON substances(cas_number);")
    conn.commit()
    return conn


conn = init_and_migrate_db()


# --- SMART COLUMN & CONTENT DETECTION ---
def normalize_header(h):
    if h is None:
        return ""
    return re.sub(r"[^a-z0-9]", "", str(h).strip().lower())


def detect_columns(headers):
    norm_headers = [normalize_header(h) for h in headers]

    cas_keywords = (
        "cas", "casno", "casnum", "casnumber", "casvalue",
        "casrn", "casid", "casregistry", "casregistrynumber", "childcasno",
    )
    name_keywords = (
        "chemicalname", "substancename", "substance", "chemical",
        "name", "chemname", "material", "ingredient", "iupac",
        "iupacname", "description", "ident", "compound", "title",
        "childsubstancename", "substancenameentry",
    )
    status_keywords = (
        "status", "limit", "threshold", "reason", "category", "list",
        "tags", "listscontainingthechildsubstance", "sourcelist",
        "ec", "ecno", "ecnumber", "entry", "group", "activity",
        "flag", "type", "toxicity", "hazard", "classification",
        "restriction", "notes", "remark", "regulatory", "scope",
    )

    cas_idx = next(
        (
            i for i, c in enumerate(norm_headers)
            if c in cas_keywords or c.startswith("cas") or "casno" in c or "casnum" in c or "casval" in c or "casrn" in c
        ),
        None,
    )
    name_idx = next(
        (
            i for i, c in enumerate(norm_headers)
            if i != cas_idx and any(k in c for k in name_keywords) and "cas" not in c and c != "ec"
        ),
        None,
    )
    status_idx = next(
        (
            i for i, c in enumerate(norm_headers)
            if i not in (cas_idx, name_idx) and any(k in c for k in status_keywords)
        ),
        None,
    )
    return cas_idx, name_idx, status_idx


def infer_columns_from_rows(sample_rows):
    if not sample_rows:
        return None, None, None
    num_cols = max((len(r) for r in sample_rows if r), default=0)
    if num_cols == 0:
        return None, None, None

    cas_scores = [0] * num_cols
    text_lengths = [0] * num_cols

    for row in sample_rows:
        if not row:
            continue
        for idx, val in enumerate(row):
            s = str(val).strip() if val is not None else ""
            if not s or s.lower() in ("nan", "none", "-"):
                continue
            if CAS_REGEX.match(s):
                cas_scores[idx] += 1
            elif not s.replace(".", "").isdigit():
                text_lengths[idx] += len(s)

    if max(cas_scores) == 0:
        return None, None, None

    cas_idx = cas_scores.index(max(cas_scores))
    name_candidates = [(text_lengths[i], i) for i in range(num_cols) if i != cas_idx]
    name_idx = max(name_candidates)[1] if name_candidates else None
    return cas_idx, name_idx, None


def clean_identifier(cas_val, name_val):
    cas = str(cas_val).strip() if cas_val is not None else ""
    name = str(name_val).strip() if name_val is not None else ""

    if normalize_header(cas) in ("cas", "casno", "casnumber", "casvalue", "casrn", "casid", "childcasno"):
        return None, None

    if not name or name.lower() in ("nan", "none", ""):
        return None, None

    if not cas or cas.lower() in ("nan", "none", "-", "n/a", "na", "not applicable", "no cas", "name", "ecno"):
        cas = f"NO-CAS ({name[:60]})"

    return cas, name


def bulk_upsert_batch(cursor, batch):
    deduped = {}
    for cas, name, status, source in batch:
        deduped[(cas, source)] = (cas, name, status, source)

    cursor.executemany(
        """
        INSERT INTO substances (cas_number, chemical_name, status_or_limit, source_url, last_updated)
        VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(cas_number, source_url) DO UPDATE SET
            chemical_name=excluded.chemical_name,
            status_or_limit=excluded.status_or_limit,
            last_updated=CURRENT_TIMESTAMP
        """,
        list(deduped.values()),
    )


def ingest_dataframe(df, source_label):
    if df is None or df.empty:
        return False, "The extracted table is empty."

    cas_idx, name_idx, status_idx = detect_columns(df.columns)

    if cas_idx is None or name_idx is None:
        for row_i in range(min(30, len(df))):
            c_i, n_i, s_i = detect_columns(df.iloc[row_i].tolist())
            if c_i is not None and n_i is not None:
                df = df.iloc[row_i + 1:].reset_index(drop=True)
                cas_idx, name_idx, status_idx = c_i, n_i, s_i
                break

    if cas_idx is None or name_idx is None:
        cas_idx, name_idx, status_idx = infer_columns_from_rows(df.head(30).values.tolist())

    if cas_idx is None or name_idx is None:
        return False, "Table does not contain chemical CAS/Name columns."

    cursor = conn.cursor()
    batch = []
    for row in df.itertuples(index=False):
        if len(row) <= max(cas_idx, name_idx):
            continue
        cas, name = clean_identifier(row[cas_idx], row[name_idx])
        if not cas:
            continue
        status = (
            str(row[status_idx]).strip()
            if (status_idx is not None and len(row) > status_idx and str(row[status_idx]).strip() not in ("", "nan", "None"))
            else "Listed"
        )
        batch.append((cas, name, status, source_label))

    if not batch:
        return False, "No valid chemical rows found."

    bulk_upsert_batch(cursor, batch)
    conn.commit()
    return True, f"Synced {len(batch):,} substances."


def stream_excel_to_db(file_obj, source_label, progress_bar=None, status_text=None):
    wb = openpyxl.load_workbook(file_obj, read_only=True, data_only=True)
    cursor = conn.cursor()
    total_processed = 0
    sheets_imported = 0

    for sheet_name in wb.sheetnames:
        if normalize_header(sheet_name) in ("readme", "summary", "tags", "tagfinder", "sources", "changelog"):
            continue

        ws = wb[sheet_name]
        rows_iter = ws.iter_rows(values_only=True)
        cas_idx = name_idx = status_idx = None
        buffered_rows = []

        for _ in range(35):
            try:
                row = next(rows_iter)
            except StopIteration:
                break
            buffered_rows.append(row)
            c_i, n_i, s_i = detect_columns(row)
            if c_i is not None and n_i is not None:
                cas_idx, name_idx, status_idx = c_i, n_i, s_i
                buffered_rows.clear()
                break

        if cas_idx is None or name_idx is None:
            cas_idx, name_idx, status_idx = infer_columns_from_rows(buffered_rows)

        if cas_idx is None or name_idx is None:
            continue

        sheets_imported += 1
        batch = []

        def handle_row(r):
            if not r or len(r) <= max(cas_idx, name_idx):
                return
            cas, name = clean_identifier(r[cas_idx], r[name_idx])
            if not cas:
                return
            raw_status = r[status_idx] if (status_idx is not None and len(r) > status_idx) else None
            status = str(raw_status).strip() if raw_status not in (None, "") else "Listed"
            batch.append((cas, name, status, source_label))

        for r in buffered_rows:
            handle_row(r)
        buffered_rows.clear()

        for row in rows_iter:
            handle_row(row)
            if len(batch) >= 50000:
                bulk_upsert_batch(cursor, batch)
                conn.commit()
                total_processed += len(batch)
                batch.clear()
                if status_text:
                    status_text.text(f"Sheet '{sheet_name}': Synced {total_processed:,} rows...")

        if batch:
            bulk_upsert_batch(cursor, batch)
            conn.commit()
            total_processed += len(batch)
            batch.clear()

    wb.close()
    gc.collect()
    if progress_bar:
        progress_bar.progress(100)

    if total_processed == 0:
        return False, "No sheet in this Excel workbook contained recognizable CAS and Chemical/Substance Name columns."
    return True, f"Successfully synced {total_processed:,} substances across {sheets_imported} sheet(s)."


def stream_csv_to_db(file_obj, source_label, progress_bar=None, status_text=None):
    raw_bytes = file_obj.read() if hasattr(file_obj, "read") else file_obj
    text_stream = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text_stream = io.StringIO(raw_bytes.decode(enc))
            break
        except UnicodeDecodeError:
            continue

    if text_stream is None:
        return False, "Could not decode CSV file text encoding."

    first_lines = text_stream.getvalue()[:4096]
    sep = ";" if first_lines.count(";") > first_lines.count(",") else ("\t" if first_lines.count("\t") > first_lines.count(",") else ",")
    text_stream.seek(0)

    cursor = conn.cursor()
    total_processed = 0
    cas_idx = name_idx = status_idx = None
    header_resolved = False

    for chunk in pd.read_csv(
        text_stream, chunksize=50000, dtype=str, keep_default_na=False, header=None, sep=sep, on_bad_lines="skip"
    ):
        if not header_resolved:
            for r_i in range(min(30, len(chunk))):
                c_i, n_i, s_i = detect_columns(chunk.iloc[r_i].tolist())
                if c_i is not None and n_i is not None:
                    cas_idx, name_idx, status_idx = c_i, n_i, s_i
                    chunk = chunk.iloc[r_i + 1:]
                    header_resolved = True
                    break
            if not header_resolved:
                cas_idx, name_idx, status_idx = infer_columns_from_rows(chunk.head(30).values.tolist())
                header_resolved = True

        if cas_idx is None or name_idx is None:
            return False, "Could not detect CAS and Chemical Name columns in this CSV."

        batch = []
        for row in chunk.itertuples(index=False):
            if len(row) <= max(cas_idx, name_idx):
                continue
            cas, name = clean_identifier(row[cas_idx], row[name_idx])
            if not cas:
                continue
            status = str(row[status_idx]).strip() if (status_idx is not None and len(row) > status_idx and str(row[status_idx]).strip()) else "Listed"
            batch.append((cas, name, status, source_label))

        if batch:
            bulk_upsert_batch(cursor, batch)
            conn.commit()
            total_processed += len(batch)
            if status_text:
                status_text.text(f"Synced {total_processed:,} rows...")

    gc.collect()
    if progress_bar:
        progress_bar.progress(100)
    return True, f"Successfully synced {total_processed:,} substances."


def process_zip_bytes(zip_bytes, source_label, progress_bar=None, status_text=None):
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        data_files = sorted(
            [
                f for f in zf.infolist()
                if not f.is_dir() and f.filename.lower().endswith((".csv", ".xlsx"))
            ],
            key=lambda f: f.file_size,
            reverse=True,
        )
        if not data_files:
            return False, "No .csv or .xlsx files found inside the .zip archive."

        any_success = False
        messages = []
        for target_file in data_files:
            if status_text:
                status_text.text(f"Extracting {target_file.filename} from ZIP...")
            with zf.open(target_file) as extracted_stream:
                data = extracted_stream.read()
                if target_file.filename.lower().endswith(".csv"):
                    ok, msg = stream_csv_to_db(data, source_label, progress_bar, status_text)
                else:
                    ok, msg = stream_excel_to_db(io.BytesIO(data), source_label, progress_bar, status_text)
                if ok:
                    any_success = True
                    messages.append(f"{target_file.filename}: {msg}")

        if any_success:
            return True, " | ".join(messages)
        return False, "ZIP files did not contain recognizable CAS/Chemical Name columns."


def smart_get(url):
    """Fetches URL directly first, falling back to public web relays + headless renderer on 403/blocks."""
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Accept": "application/json, text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
    }
    try:
        resp = requests.get(url, headers=headers, timeout=35)
        if resp.status_code == 200 and len(resp.content) > 300:
            return resp
    except Exception:
        pass

    encoded = quote(url, safe="")
    relays = [
        f"https://api.allorigins.win/raw?url={encoded}",
        f"https://corsproxy.io/?{encoded}",
        f"https://api.codetabs.com/v1/proxy?quest={encoded}",
        f"https://r.jina.ai/{url}",
    ]
    for relay in relays:
        try:
            r = requests.get(relay, headers={"User-Agent": headers["User-Agent"]}, timeout=40)
            if r.status_code == 200 and len(r.content) > 300:
                return r
        except Exception:
            continue

    resp = requests.get(url, headers=headers, timeout=35)
    resp.raise_for_status()
    return resp


def extract_cas_from_markdown_or_text(text, source_label):
    batch = []
    seen = set()

    for line in text.splitlines():
        if "|" in line:
            cells = [c.strip() for c in line.split("|") if c.strip()]
            cas_match = next((c for c in cells if CAS_REGEX.match(c)), None)
            if cas_match and cas_match not in seen:
                name_candidates = [
                    c for c in cells
                    if c != cas_match
                    and not re.fullmatch(r"\d{3}-\d{3}-\d", c)
                    and len(c) > 2
                    and not c.startswith("---")
                ]
                if name_candidates:
                    name = max(name_candidates, key=len)[:200]
                    seen.add(cas_match)
                    batch.append((cas_match, name, "Synced via Auto-Relay", source_label))

    if not batch:
        return False, "Portal requires interactive search or blocked cloud IP."

    cursor = conn.cursor()
    bulk_upsert_batch(cursor, batch)
    conn.commit()
    return True, f"Synced {len(batch):,} substances via Auto-Relay."


def fetch_from_url(target_url, custom_label=None):
    source_label = custom_label or target_url
    try:
        response = smart_get(target_url)
        content_type = response.headers.get("Content-Type", "").lower()

        # 1. Handle EU Open Data JSON API endpoints
        if "json" in content_type or target_url.startswith("https://data.europa.eu/api/"):
            data = response.json()
            distributions = data.get("result", {}).get("distributions", [])
            for dist in distributions:
                fmt = str(dist.get("format", {}).get("id", "")).lower()
                access_urls = dist.get("access_url", []) + dist.get("download_url", [])
                for u in access_urls:
                    if any(ext in fmt or ext in u.lower() for ext in ("csv", "xlsx", "xls", "zip")):
                        try:
                            file_resp = smart_get(u)
                            if "csv" in fmt or u.lower().endswith(".csv"):
                                ok, msg = stream_csv_to_db(file_resp.content, source_label)
                            elif "zip" in fmt or u.lower().endswith(".zip"):
                                ok, msg = process_zip_bytes(file_resp.content, source_label)
                            else:
                                ok, msg = stream_excel_to_db(io.BytesIO(file_resp.content), source_label)
                            if ok:
                                return True, f"Synced from EU Open Data: {msg}"
                        except Exception:
                            continue
            return False, "EU Open Data mirror points to ECHA host that blocks cloud IPs."

        if "zip" in content_type or target_url.lower().endswith(".zip"):
            return process_zip_bytes(response.content, source_label)
        if "csv" in content_type or target_url.lower().endswith(".csv"):
            return stream_csv_to_db(response.content, source_label)
        if "spreadsheet" in content_type or "excel" in content_type or target_url.lower().endswith(".xlsx"):
            return stream_excel_to_db(io.BytesIO(response.content), source_label)

        soup = BeautifulSoup(response.text, "lxml")
        all_links = soup.find_all("a", href=True)

        # 2. Check ZIP links first (prioritizing TSCA/CSV/Chemical archives)
        zip_links = [
            a for a in all_links
            if ".zip" in a["href"].lower() and "access" not in a.get_text(" ", strip=True).lower()
        ]
        zip_links.sort(
            key=lambda a: any(k in (a["href"] + a.get_text()).lower() for k in ("tsca", "inv", "csv", "chem", "list")),
            reverse=True,
        )
        for a in zip_links:
            try:
                file_resp = smart_get(urljoin(target_url, a["href"]))
                ok, msg = process_zip_bytes(file_resp.content, source_label)
                if ok:
                    return True, f"Auto-extracted ZIP: {msg}"
            except Exception:
                continue

        # 3. Check CSV / Excel dataset links
        data_links = [
            a for a in all_links
            if any(ext in a["href"].lower() for ext in [".csv", ".xlsx"])
            or any(k in a.get_text(" ", strip=True).lower() for k in ["[csv]", "[xlsx]", "download csv", "download xlsx", "chemical list"])
        ]
        data_links.sort(
            key=lambda a: ".csv" in a["href"].lower() or "csv" in a.get_text().lower(),
            reverse=True,
        )
        for a in data_links:
            href = a["href"]
            txt = a.get_text(" ", strip=True).lower()
            try:
                file_resp = smart_get(urljoin(target_url, href))
                if ".csv" in href.lower() or "csv" in txt or "csv" in file_resp.headers.get("Content-Type", "").lower():
                    ok, msg = stream_csv_to_db(file_resp.content, source_label)
                else:
                    ok, msg = stream_excel_to_db(io.BytesIO(file_resp.content), source_label)
                if ok:
                    return True, f"Auto-downloaded dataset: {msg}"
            except Exception:
                continue

        # 4. Check HTML tables on the page
        try:
            tables = pd.read_html(io.StringIO(response.text))
            for tbl in sorted(tables, key=len, reverse=True):
                ok, msg = ingest_dataframe(tbl, source_label)
                if ok:
                    return True, msg
        except ValueError:
            pass

        # 5. Check Markdown tables returned by headless browser relay
        return extract_cas_from_markdown_or_text(response.text, source_label)
    except Exception as e:
        return False, f"Sync error: {type(e).__name__}: {e}"


# --- SIDEBAR: DATA INGESTION ---
st.sidebar.header("📥 Sync & Upload Database")

st.sidebar.subheader("1. Auto-Sync Open Feeds")
if st.sidebar.button("Select All Public Sources"):
    st.session_state["preset_select"] = list(PRESET_SOURCES.keys())

selected_presets = st.sidebar.multiselect(
    "Select regulatory websites to sync:",
    options=list(PRESET_SOURCES.keys()),
    default=list(PRESET_SOURCES.keys()),
    key="preset_select",
)

if st.sidebar.button("🚀 Sync Selected Feeds", type="primary"):
    if not selected_presets:
        st.sidebar.warning("Please select at least one source above.")
    else:
        for label in selected_presets:
            with st.sidebar.status(f"Syncing {label}...", expanded=False) as status:
                ok, msg = fetch_from_url(PRESET_SOURCES[label], custom_label=label)
                if ok:
                    status.update(label=f"✅ {label}: {msg}", state="complete")
                else:
                    status.update(label=f"⚠️ {label}: {msg}", state="error")
                gc.collect()

st.sidebar.markdown("---")

st.sidebar.subheader("2. Sync Custom URL")
url_input = st.sidebar.text_input("Paste webpage, CSV, Excel, or ZIP URL:")
if st.sidebar.button("Fetch & Sync URL"):
    if url_input:
        with st.spinner("Auto-relaying & reading website..."):
            ok, msg = fetch_from_url(url_input.strip())
            if ok:
                st.sidebar.success(msg)
            else:
                st.sidebar.error(msg)
            gc.collect()

st.sidebar.markdown("---")

st.sidebar.subheader("3. Upload Master Files (Multi-Sheet / 1M+ Rows)")
st.sidebar.caption("Supports multi-tab .xlsx, .csv (any separator/encoding), and .zip.")
uploaded_files = st.sidebar.file_uploader(
    "Upload one or more master files",
    type=["xlsx", "csv", "zip"],
    accept_multiple_files=True,
)
if uploaded_files:
    if st.sidebar.button("Import Uploaded Master File(s)"):
        for up_file in uploaded_files:
            progress_bar = st.sidebar.progress(10)
            status_text = st.sidebar.empty()
            status_text.text(f"Importing {up_file.name}...")
            try:
                fname = up_file.name.lower()
                if fname.endswith(".zip"):
                    ok, msg = process_zip_bytes(up_file.read(), f"Master: {up_file.name}", progress_bar, status_text)
                elif fname.endswith(".csv"):
                    ok, msg = stream_csv_to_db(up_file.read(), f"Master: {up_file.name}", progress_bar, status_text)
                else:
                    ok, msg = stream_excel_to_db(up_file, f"Master: {up_file.name}", progress_bar, status_text)
                if ok:
                    st.sidebar.success(f"{up_file.name}: {msg}")
                else:
                    st.sidebar.error(f"{up_file.name}: {msg}")
            except Exception as e:
                st.sidebar.error(f"{up_file.name} error: {e}")
            finally:
                gc.collect()

st.sidebar.markdown("---")
if st.sidebar.button("🗑️ Reset / Repair Database"):
    try:
        conn.close()
    except Exception:
        pass
    reset_db_files()
    st.rerun()

# --- MAIN AREA: SEARCH & FILTER ---
col1, col2 = st.columns(2)
total_rows = conn.execute("SELECT COUNT(*) FROM substances").fetchone()[0]
unique_cas = conn.execute("SELECT COUNT(DISTINCT cas_number) FROM substances").fetchone()[0]
col1.metric("Total Regulatory Records", f"{total_rows:,}")
col2.metric("Unique CAS Substances", f"{unique_cas:,}")

sources_list = ["All Sources"] + [
    r[0] for r in conn.execute("SELECT DISTINCT source_url FROM substances ORDER BY source_url").fetchall()
]
filter_col1, filter_col2 = st.columns([2, 1])
search_query = filter_col1.text_input("🔍 Search across all substances by Chemical Name or CAS Number:")
selected_source = filter_col2.selectbox("Filter by Regulation / Master File:", sources_list)

query_parts = [
    "SELECT cas_number AS 'CAS Number',",
    "chemical_name AS 'Chemical Name',",
    "status_or_limit AS 'Status / Notes',",
    "source_url AS 'Regulation / Source',",
    "last_updated AS 'Last Updated'",
    "FROM substances WHERE 1=1",
]
params = []

if search_query:
    query_parts.append("AND (cas_number LIKE ? OR chemical_name LIKE ?)")
    p = f"%{search_query.strip()}%"
    params.extend([p, p])

if selected_source != "All Sources":
    query_parts.append("AND source_url = ?")
    params.append(selected_source)

query_parts.append("LIMIT 500")
df_display = pd.read_sql_query(" ".join(query_parts), conn, params=params)

if len(df_display) == 500:
    st.caption("Showing first 500 matching rows for browser speed. Use the search box or filter to narrow results.")

st.dataframe(df_display, use_container_width=True, hide_index=True)
