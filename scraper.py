import gc
import io
import os
import re
import sqlite3
from urllib.parse import urljoin
import zipfile
import openpyxl
import pandas as pd
from playwright.sync_api import sync_playwright

ECHA_PAGES = {
    "EU REACH SVHC Candidate List": "https://echa.europa.eu/candidate-list-table",
    "EU REACH Authorisation List (Annex XIV)": "https://echa.europa.eu/authorisation-list",
    "EU REACH Restriction List (Annex XVII)": "https://echa.europa.eu/substances-restricted-under-reach",
    "EU POPs Regulation List": "https://echa.europa.eu/list-of-substances-subject-to-pops-regulation",
}

DIRECT_FEEDS = {
    "US EPA TSCA Inventory": "https://www.epa.gov/tsca-inventory/how-access-tsca-inventory",
    "California Prop 65 List": "https://oehha.ca.gov/sites/default/files/media/2025-01/p65chemicalslist.csv",
}

CAS_REGEX = re.compile(r"^\d{2,7}-\d{2}-\d$")


def init_db():
    conn = sqlite3.connect("chemicals.db")
    conn.execute("PRAGMA journal_mode = WAL;")
    conn.execute("PRAGMA synchronous = NORMAL;")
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


def normalize_header(h):
    if h is None:
        return ""
    return re.sub(r"[^a-z0-9]", "", str(h).strip().lower())


def detect_columns(headers):
    norm_headers = [normalize_header(h) for h in headers]
    cas_keywords = ("cas", "casno", "casnum", "casnumber", "casvalue", "casrn", "casid")
    name_keywords = ("chemicalname", "substancename", "substance", "chemical", "name", "description")
    status_keywords = ("status", "limit", "reason", "category", "list", "ec", "entry", "toxicity")

    cas_idx = next((i for i, c in enumerate(norm_headers) if c in cas_keywords or c.startswith("cas")), None)
    name_idx = next((i for i, c in enumerate(norm_headers) if i != cas_idx and any(k in c for k in name_keywords) and "cas" not in c and c != "ec"), None)
    status_idx = next((i for i, c in enumerate(norm_headers) if i not in (cas_idx, name_idx) and any(k in c for k in status_keywords)), None)
    return cas_idx, name_idx, status_idx


def clean_identifier(cas_val, name_val):
    cas = str(cas_val).strip() if cas_val is not None else ""
    name = str(name_val).strip() if name_val is not None else ""
    if normalize_header(cas) in ("cas", "casno", "casnumber", "casvalue", "casrn", "casid"):
        return None, None
    if not name or name.lower() in ("nan", "none", ""):
        return None, None
    if not cas or cas.lower() in ("nan", "none", "-", "n/a", "na", "not applicable", "no cas"):
        cas = f"NO-CAS ({name[:60]})"
    return cas, name


def upsert_rows(conn, rows):
    if not rows:
        return 0
    deduped = {(r[0], r[3]): r for r in rows}
    cursor = conn.cursor()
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
    conn.commit()
    return len(deduped)


def import_csv_bytes(conn, raw_bytes, label):
    text_stream = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text_stream = io.StringIO(raw_bytes.decode(enc))
            break
        except UnicodeDecodeError:
            continue
    if text_stream is None:
        return 0

    first_lines = text_stream.getvalue()[:4096]
    sep = ";" if first_lines.count(";") > first_lines.count(",") else ("\t" if first_lines.count("\t") > first_lines.count(",") else ",")
    text_stream.seek(0)

    total = 0
    cas_idx = name_idx = status_idx = None
    resolved = False
    for chunk in pd.read_csv(text_stream, chunksize=50000, dtype=str, keep_default_na=False, header=None, sep=sep, on_bad_lines="skip"):
        if not resolved:
            for r_i in range(min(30, len(chunk))):
                c_i, n_i, s_i = detect_columns(chunk.iloc[r_i].tolist())
                if c_i is not None and n_i is not None:
                    cas_idx, name_idx, status_idx = c_i, n_i, s_i
                    chunk = chunk.iloc[r_i + 1:]
                    resolved = True
                    break
        if cas_idx is None or name_idx is None:
            return 0
        batch = []
        for row in chunk.itertuples(index=False):
            if len(row) <= max(cas_idx, name_idx):
                continue
            cas, name = clean_identifier(row[cas_idx], row[name_idx])
            if not cas:
                continue
            status = str(row[status_idx]).strip() if (status_idx is not None and len(row) > status_idx and str(row[status_idx]).strip()) else "Listed"
            batch.append((cas, name, status, label))
        total += upsert_rows(conn, batch)
    gc.collect()
    return total


def accept_echa_legal_notice(page):
    """Finds and checks the ECHA Legal Notice checkbox and clicks Accept/Continue."""
    page.wait_for_timeout(2500)
    # 1. Check any legal notice / disclaimer checkbox
    checkboxes = page.locator("input[type='checkbox']")
    for i in range(checkboxes.count()):
        cb = checkboxes.nth(i)
        try:
            if cb.is_visible() and not cb.is_checked():
                cb.check(force=True)
                page.wait_for_timeout(500)
        except Exception:
            pass

    # 2. Click Accept / Agree / Continue button
    for text in ["Accept", "Agree", "Continue", "OK", "Submit"]:
        btn = page.locator(f"button:has-text('{text}'), input[type='submit'][value*='{text}']").first
        try:
            if btn.count() > 0 and btn.is_visible():
                btn.click(timeout=3000)
                page.wait_for_timeout(2500)
                break
        except Exception:
            pass


def run_browser_bot():
    conn = init_db()
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            accept_downloads=True,
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        )
        page = context.new_page()

        # --- PART 1: ECHA Portals (Checks Accept Box + Clicks Export CSV) ---
        for label, url in ECHA_PAGES.items():
            print(f"Opening {label}...")
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=60000)
                accept_echa_legal_notice(page)

                # Try clicking ECHA's built-in Export -> CSV button
                exported = False
                export_btn = page.locator("button:has-text('Export'), a:has-text('Export')").first
                if export_btn.count() > 0 and export_btn.is_visible():
                    export_btn.click()
                    page.wait_for_timeout(1000)
                    csv_opt = page.locator("a:has-text('CSV'), button:has-text('CSV'), li:has-text('CSV')").first
                    if csv_opt.count() > 0:
                        with page.expect_download(timeout=30000) as download_info:
                            csv_opt.click()
                        download = download_info.value
                        path = download.path()
                        with open(path, "rb") as f:
                            count = import_csv_bytes(conn, f.read(), label)
                        print(f"  -> Exported & synced {count:,} substances from {label}.")
                        exported = True

                # Fallback: read HTML table directly if Export button wasn't present
                if not exported:
                    tables = pd.read_html(io.StringIO(page.content()))
                    if tables:
                        biggest = max(tables, key=len)
                        cas_idx, name_idx, status_idx = detect_columns(biggest.columns)
                        if cas_idx is not None and name_idx is not None:
                            batch = []
                            for r in biggest.itertuples(index=False):
                                cas, name = clean_identifier(r[cas_idx], r[name_idx])
                                if cas:
                                    st_val = str(r[status_idx]).strip() if status_idx is not None else "Listed"
                                    batch.append((cas, name, st_val, label))
                            count = upsert_rows(conn, batch)
                            print(f"  -> Synced {count:,} substances from table on {label}.")
            except Exception as e:
                print(f"  -> Could not read {label}: {e}")

        # --- PART 2: US EPA TSCA & Prop 65 ---
        try:
            print("Opening California Prop 65...")
            resp = context.request.get(DIRECT_FEEDS["California Prop 65 List"], timeout=60000)
            if resp.status == 200:
                count = import_csv_bytes(conn, resp.body(), "California Prop 65 List")
                print(f"  -> Synced {count:,} substances from Prop 65.")
        except Exception as e:
            print(f"  -> Prop 65 skipped: {e}")

        try:
            print("Opening US EPA TSCA Inventory...")
            page.goto(DIRECT_FEEDS["US EPA TSCA Inventory"], wait_until="domcontentloaded", timeout=60000)
            links = page.eval_on_selector_all("a[href]", "els => els.map(e => ({href: e.href, text: e.innerText}))")
            for link in links:
                if ".zip" in link["href"].lower() and "tsca" in (link["href"] + link["text"]).lower():
                    resp = context.request.get(link["href"], timeout=90000)
                    with zipfile.ZipFile(io.BytesIO(resp.body())) as zf:
                        for f_info in zf.infolist():
                            if f_info.filename.lower().endswith(".csv"):
                                with zf.open(f_info) as zf_stream:
                                    count = import_csv_bytes(conn, zf_stream.read(), "US EPA TSCA Inventory")
                                    print(f"  -> Synced {count:,} substances from {f_info.filename}.")
                    break
        except Exception as e:
            print(f"  -> TSCA skipped: {e}")

        browser.close()
    conn.close()


if __name__ == "__main__":
    run_browser_bot()
