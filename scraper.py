import gc
import io
import re
import sqlite3
from urllib.parse import urljoin
import zipfile
import openpyxl
import pandas as pd
from playwright.sync_api import sync_playwright

SOURCES = {
    "US EPA TSCA Inventory": "https://www.epa.gov/tsca-inventory/how-access-tsca-inventory",
    "California Prop 65 List": "https://oehha.ca.gov/sites/default/files/media/downloads/proposition-65//p65chemicalslist.xlsx",
    "EU REACH SVHC Candidate List": "https://echa.europa.eu/candidate-list-table",
    "EU REACH Authorisation List (Annex XIV)": "https://echa.europa.eu/authorisation-list",
    "EU REACH Restriction List (Annex XVII)": "https://echa.europa.eu/substances-restricted-under-reach",
    "EU POPs Regulation List": "https://echa.europa.eu/list-of-substances-subject-to-pops-regulation",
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
    cas_keywords = ("cas", "casno", "casnum", "casnumber", "casvalue", "casrn", "casid", "casregistry")
    name_keywords = ("chemicalname", "substancename", "substance", "chemical", "name", "chemname", "material", "ingredient", "iupac", "description")
    status_keywords = ("status", "limit", "threshold", "reason", "category", "list", "ec", "ecno", "entry", "group", "activity", "flag", "type", "toxicity")

    cas_idx = next((i for i, c in enumerate(norm_headers) if c in cas_keywords or c.startswith("cas")), None)
    name_idx = next((i for i, c in enumerate(norm_headers) if i != cas_idx and any(k in c for k in name_keywords) and "cas" not in c and c != "ec"), None)
    status_idx = next((i for i, c in enumerate(norm_headers) if i not in (cas_idx, name_idx) and any(k in c for k in status_keywords)), None)
    return cas_idx, name_idx, status_idx


def infer_columns_from_rows(sample_rows):
    if not sample_rows:
        return None, None, None
    num_cols = max(len(r) for r in sample_rows if r)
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


def is_valid_cas(val):
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "-", "n/a", "na"):
        return False
    return normalize_header(s) not in ("cas", "casno", "casnumber", "casvalue", "casrn", "casid")


def upsert_rows(conn, rows):
    if not rows:
        return 0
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
        rows,
    )
    conn.commit()
    return len(rows)


def import_dataframe(conn, df, label):
    cas_idx, name_idx, status_idx = detect_columns(df.columns)
    if cas_idx is None or name_idx is None:
        for r_i in range(min(25, len(df))):
            c_i, n_i, s_i = detect_columns(df.iloc[r_i].tolist())
            if c_i is not None and n_i is not None:
                df = df.iloc[r_i + 1:].reset_index(drop=True)
                cas_idx, name_idx, status_idx = c_i, n_i, s_i
                break
    if cas_idx is None or name_idx is None:
        cas_idx, name_idx, status_idx = infer_columns_from_rows(df.head(30).values.tolist())
    if cas_idx is None or name_idx is None:
        return 0

    batch = []
    for row in df.itertuples(index=False):
        if len(row) <= max(cas_idx, name_idx):
            continue
        cas = str(row[cas_idx]).strip()
        name = str(row[name_idx]).strip()
        status = str(row[status_idx]).strip() if (status_idx is not None and len(row) > status_idx) else "Listed"
        if is_valid_cas(cas):
            batch.append((cas, name, status, label))
    return upsert_rows(conn, batch)


def import_excel_bytes(conn, raw_bytes, label):
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)
    cas_idx = name_idx = status_idx = None
    buffered = []
    for _ in range(30):
        try:
            row = next(rows_iter)
        except StopIteration:
            break
        buffered.append(row)
        c_i, n_i, s_i = detect_columns(row)
        if c_i is not None and n_i is not None:
            cas_idx, name_idx, status_idx = c_i, n_i, s_i
            buffered.clear()
            break
    if cas_idx is None or name_idx is None:
        cas_idx, name_idx, status_idx = infer_columns_from_rows(buffered)
    if cas_idx is None or name_idx is None:
        wb.close()
        return 0

    batch = []
    total = 0
    for r in buffered + list(rows_iter):
        if not r or len(r) <= max(cas_idx, name_idx):
            continue
        cas = str(r[cas_idx]).strip() if r[cas_idx] is not None else ""
        name = str(r[name_idx]).strip() if r[name_idx] is not None else ""
        status = str(r[status_idx]).strip() if (status_idx is not None and len(r) > status_idx and r[status_idx] is not None) else "Listed"
        if is_valid_cas(cas):
            batch.append((cas, name, status, label))
        if len(batch) >= 50000:
            total += upsert_rows(conn, batch)
            batch.clear()
    total += upsert_rows(conn, batch)
    wb.close()
    gc.collect()
    return total


def import_csv_stream(conn, stream, label):
    total = 0
    cas_idx = name_idx = status_idx = None
    resolved = False
    for chunk in pd.read_csv(stream, chunksize=50000, dtype=str, keep_default_na=False, header=None):
        if not resolved:
            for r_i in range(min(25, len(chunk))):
                c_i, n_i, s_i = detect_columns(chunk.iloc[r_i].tolist())
                if c_i is not None and n_i is not None:
                    cas_idx, name_idx, status_idx = c_i, n_i, s_i
                    chunk = chunk.iloc[r_i + 1:]
                    resolved = True
                    break
            if not resolved:
                cas_idx, name_idx, status_idx = infer_columns_from_rows(chunk.head(30).values.tolist())
                resolved = True
        if cas_idx is None or name_idx is None:
            return 0
        batch = []
        for row in chunk.itertuples(index=False):
            if len(row) <= max(cas_idx, name_idx):
                continue
            cas = str(row[cas_idx]).strip()
            name = str(row[name_idx]).strip()
            status = str(row[status_idx]).strip() if (status_idx is not None and len(row) > status_idx) else "Listed"
            if is_valid_cas(cas):
                batch.append((cas, name, status, label))
        total += upsert_rows(conn, batch)
    gc.collect()
    return total


def run_scraper():
    conn = init_db()
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
        )
        page = context.new_page()

        for label, url in SOURCES.items():
            print(f"Checking {label}...")
            try:
                if url.lower().endswith(".xlsx"):
                    resp = context.request.get(url, timeout=60000)
                    count = import_excel_bytes(conn, resp.body(), label)
                    print(f"  -> Synced {count:,} rows from Excel.")
                    continue

                page.goto(url, wait_until="networkidle", timeout=60000)
                page.wait_for_timeout(3000)

                # Dismiss cookie banners if present
                for btn_text in ["Accept", "Agree", "Allow all", "OK"]:
                    btn = page.locator(f"button:has-text('{btn_text}')").first
                    if btn.count() > 0:
                        try:
                            btn.click(timeout=2000)
                            page.wait_for_timeout(1000)
                        except Exception:
                            pass

                # Check for ZIP / CSV / Excel download links on the page
                links = page.eval_on_selector_all("a[href]", "els => els.map(e => ({href: e.href, text: e.innerText}))")
                downloaded = False
                for link in links:
                    href = link["href"]
                    txt = (link["text"] or "").lower()
                    if ".zip" in href.lower() and "access" not in txt:
                        resp = context.request.get(href, timeout=90000)
                        with zipfile.ZipFile(io.BytesIO(resp.body())) as zf:
                            data_files = [f for f in zf.infolist() if not f.is_dir() and f.filename.lower().endswith((".csv", ".xlsx"))]
                            if data_files:
                                biggest = max(data_files, key=lambda f: f.file_size)
                                with zf.open(biggest) as f_stream:
                                    count = import_csv_stream(conn, f_stream, label) if biggest.filename.lower().endswith(".csv") else import_excel_bytes(conn, f_stream.read(), label)
                                    print(f"  -> Synced {count:,} rows from ZIP.")
                                    downloaded = True
                                    break
                if downloaded:
                    continue

                # Expand ECHA / portal pagination if dropdown exists
                selects = page.locator("select")
                for i in range(selects.count()):
                    try:
                        options = selects.nth(i).locator("option").all_inner_texts()
                        for opt in ["500", "200", "100", "All"]:
                            if any(opt in o for o in options):
                                selects.nth(i).select_option(label=next(o for o in options if opt in o))
                                page.wait_for_timeout(3000)
                                break
                    except Exception:
                        pass

                # Read rendered HTML tables
                html = page.content()
                tables = pd.read_html(io.StringIO(html))
                if tables:
                    biggest_table = max(tables, key=len)
                    count = import_dataframe(conn, biggest_table, label)
                    print(f"  -> Synced {count:,} rows from webpage table.")
            except Exception as e:
                print(f"  -> Skipped {label}: {e}")

        browser.close()
    conn.close()


if __name__ == "__main__":
    run_scraper()
