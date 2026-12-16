import gc
import io
import re
import sqlite3
from urllib.parse import urljoin
import zipfile
import openpyxl
import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup
from curl_cffi import requests as cffi_requests

# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Chemical Substance Database", layout="wide")
st.title("🧪 High-Volume Chemical & Regulatory Substance Database")


# --- DATABASE SETUP (Optimized SQLite) ---
@st.cache_resource
def get_connection():
    conn = sqlite3.connect("chemicals.db", check_same_thread=False)
    conn.execute("PRAGMA journal_mode = WAL;")
    conn.execute("PRAGMA synchronous = NORMAL;")
    conn.execute("PRAGMA cache_size = -64000;")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS substances (
            cas_number TEXT PRIMARY KEY,
            chemical_name TEXT,
            status_or_limit TEXT,
            source_url TEXT,
            last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_chem_name ON substances(chemical_name);"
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
        ON CONFLICT(cas_number) DO UPDATE SET
            chemical_name=excluded.chemical_name,
            status_or_limit=excluded.status_or_limit,
            source_url=excluded.source_url,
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

        # Pick the largest file inside the zip (e.g., TSCAINV_072026.csv over PMNACC)
        target_file = max(data_files, key=lambda f: f.file_size)
        if status_text:
            status_text.text(f"Extracting {target_file.filename} from ZIP...")

        with zf.open(target_file) as extracted_stream:
            if target_file.filename.lower().endswith(".csv"):
                return stream_csv_to_db(
                    extracted_stream,
                    f"{source_label} ({target_file.filename})",
                    progress_bar,
                    status_text,
                )
            else:
                return stream_excel_to_db(
                    io.BytesIO(extracted_stream.read()),
                    f"{source_label} ({target_file.filename})",
                    progress_bar,
                    status_text,
                )


def smart_get(url):
    """Fetches a URL using a real Chrome TLS fingerprint to bypass 403 blocks."""
    headers = {
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
        "Referer": "https://www.google.com/",
    }
    try:
        resp = cffi_requests.get(
            url, impersonate="chrome", headers=headers, timeout=40
        )
        resp.raise_for_status()
        return resp
    except Exception:
        headers["User-Agent"] = (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
        )
        resp = requests.get(url, headers=headers, timeout=40)
        resp.raise_for_status()
        return resp


def extract_cas_from_text(text, source_url):
    """Fallback parser: extracts CAS numbers (e.g., 50-00-0) and adjacent names from raw page text/JSON."""
    matches = re.findall(
        r'"([^"]{3,120})"\s*[,:]\s*"(\d{2,7}-\d{2}-\d)"|(\d{2,7}-\d{2}-\d)\s+([A-Za-z0-9\(\)\[\]\-\s,]{4,100})',
        text,
    )
    batch = []
    seen = set()
    for m in matches:
        if m[1]:
            name, cas = m[0].strip(), m[1].strip()
        else:
            cas, name = m[2].strip(), m[3].strip()
        if cas not in seen and len(name) > 2:
            seen.add(cas)
            batch.append((cas, name, "Extracted from Portal", source_url))

    if not batch:
        return False, "No structured tables or CAS records detected on this page."

    cursor = conn.cursor()
    bulk_upsert_batch(cursor, batch)
    conn.commit()
    return (
        True,
        f"Extracted {len(batch):,} substances directly from portal data.",
    )


def fetch_from_url(target_url):
    """Multi-method fetcher: handles direct ZIP/CSV/Excel feeds, embedded file links, and HTML tables."""
    try:
        response = smart_get(target_url)
        content_type = response.headers.get("Content-Type", "").lower()

        # Case 1A: Direct ZIP download URL (like EPA TSCA Inventory ZIP)
        if "zip" in content_type or target_url.lower().endswith(".zip"):
            return process_zip_bytes(response.content, target_url)

        # Case 1B: Direct CSV or Excel export link
        if "csv" in content_type or target_url.lower().endswith(".csv"):
            return stream_csv_to_db(io.BytesIO(response.content), target_url)

        if (
            "spreadsheet" in content_type
            or "excel" in content_type
            or target_url.lower().endswith((".xlsx", ".xls"))
        ):
            return stream_excel_to_db(io.BytesIO(response.content), target_url)

        html_text = response.text

        # Case 2: Page contains an embedded download link for .zip, .csv, or .xlsx
        soup = BeautifulSoup(html_text, "lxml")
        for a in soup.find_all("a", href=True):
            href = a["href"]
            link_text = a.get_text(" ", strip=True).lower()
            # Prefer CSV zip over MS Access zip when both are on the page (like EPA TSCA)
            if ".zip" in href.lower() and "access" not in link_text:
                file_url = urljoin(target_url, href)
                try:
                    file_resp = smart_get(file_url)
                    ok, msg = process_zip_bytes(file_resp.content, file_url)
                    if ok:
                        return True, f"Auto-extracted official ZIP: {msg}"
                except Exception:
                    continue

        for a in soup.find_all("a", href=True):
            href = a["href"]
            if any(ext in href.lower() for ext in [".csv", ".xlsx", ".xls"]):
                file_url = urljoin(target_url, href)
                try:
                    file_resp = smart_get(file_url)
                    if ".csv" in href.lower():
                        ok, msg = stream_csv_to_db(
                            io.BytesIO(file_resp.content), file_url
                        )
                    else:
                        ok, msg = stream_excel_to_db(
                            io.BytesIO(file_resp.content), file_url
                        )
                    if ok:
                        return True, f"Auto-downloaded official dataset: {msg}"
                except Exception:
                    continue

        # Case 3: Standard HTML tables on the webpage
        try:
            tables = pd.read_html(io.StringIO(html_text))
            if tables:
                largest_table = max(tables, key=len)
                ok, msg = ingest_dataframe(largest_table, target_url)
                if ok:
                    return True, msg
        except ValueError:
            pass

        # Case 4: Dynamic JavaScript/API portal fallback
        return extract_cas_from_text(html_text, target_url)

    except Exception as e:
        return (
            False,
            f"Could not read URL ({e}). Try uploading the downloaded file directly in Step 2 below.",
        )


def stream_excel_to_db(
    file_obj, source_label, progress_bar=None, status_text=None
):
    """Streams .xlsx rows in chunks so 1,000,000+ rows never overload RAM."""
    wb = openpyxl.load_workbook(file_obj, read_only=True, data_only=True)
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)

    try:
        headers = next(rows_iter)
    except StopIteration:
        wb.close()
        return False, "The Excel file is empty."

    cas_idx, name_idx, status_idx = detect_columns(headers)
    if cas_idx is None or name_idx is None:
        wb.close()
        return (
            False,
            "Header row must contain 'CAS' and 'Substance/Chemical Name' columns.",
        )

    cursor = conn.cursor()
    batch = []
    batch_size = 50000
    total_processed = 0

    for row in rows_iter:
        if not row or len(row) <= max(cas_idx, name_idx):
            continue
        cas = str(row[cas_idx]).strip() if row[cas_idx] is not None else ""
        name = str(row[name_idx]).strip() if row[name_idx] is not None else ""
        status = (
            str(row[status_idx]).strip()
            if (
                status_idx is not None
                and len(row) > status_idx
                and row[status_idx] is not None
            )
            else "Listed"
        )

        if cas and cas.lower() not in ("nan", "none", ""):
            batch.append((cas, name, status, source_label))

        if len(batch) >= batch_size:
            bulk_upsert_batch(cursor, batch)
            conn.commit()
            total_processed += len(batch)
            batch.clear()
            if status_text:
                status_text.text(f"Synced {total_processed:,} rows...")

    if batch:
        bulk_upsert_batch(cursor, batch)
        conn.commit()
        total_processed += len(batch)
        batch.clear()

    wb.close()
    gc.collect()
    if progress_bar:
        progress_bar.progress(100)
    return True, f"Successfully synced {total_processed:,} substances."


def stream_csv_to_db(
    file_obj, source_label, progress_bar=None, status_text=None
):
    """Streams .csv files in 50,000-row chunks."""
    cursor = conn.cursor()
    total_processed = 0

    for chunk in pd.read_csv(
        file_obj, chunksize=50000, dtype=str, keep_default_na=False
    ):
        cas_idx, name_idx, status_idx = detect_columns(chunk.columns)
        if cas_idx is None or name_idx is None:
            return (
                False,
                f"Columns found: {list(chunk.columns)}. Need 'CAS' and 'Name/Substance'.",
            )

        cas_col = chunk.columns[cas_idx]
        name_col = chunk.columns[name_idx]
        status_col = chunk.columns[status_idx] if status_idx is not None else None

        batch = []
        for row in chunk.itertuples(index=False):
            cas = str(getattr(row, cas_col, "")).strip()
            name = str(getattr(row, name_col, "")).strip()
            status = (
                str(getattr(row, status_col, "Listed")).strip()
                if status_col
                else "Listed"
            )
            if cas and cas.lower() not in ("nan", "none", ""):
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


# --- SIDEBAR: DATA INGESTION ---
st.sidebar.header("📥 Update Database")

# Option A: URL Sync
st.sidebar.subheader("1. Auto-Sync from Official URL")
url_input = st.sidebar.text_input("Paste official list, CSV, Excel, or ZIP URL:")
if st.sidebar.button("Fetch & Update from URL"):
    if url_input:
        with st.spinner("Scanning & extracting official dataset..."):
            success, message = fetch_from_url(url_input.strip())
            if success:
                st.sidebar.success(message)
            else:
                st.sidebar.error(message)
    else:
        st.sidebar.warning("Please enter a URL first.")

st.sidebar.markdown("---")

# Option B: High-Volume Manual Upload (Now supports .zip directly too!)
st.sidebar.subheader("2. Bulk Upload (.xlsx, .csv, or .zip)")
uploaded_file = st.sidebar.file_uploader(
    "Upload .xlsx, .csv, or .zip", type=["xlsx", "csv", "zip"]
)
if uploaded_file is not None:
    if st.sidebar.button("Import File Data"):
        progress_bar = st.sidebar.progress(10)
        status_text = st.sidebar.empty()
        status_text.text("Starting stream import...")
        try:
            fname = uploaded_file.name.lower()
            if fname.endswith(".zip"):
                success, message = process_zip_bytes(
                    uploaded_file.read(),
                    f"ZIP: {uploaded_file.name}",
                    progress_bar,
                    status_text,
                )
            elif fname.endswith(".csv"):
                success, message = stream_csv_to_db(
                    uploaded_file,
                    f"CSV: {uploaded_file.name}",
                    progress_bar,
                    status_text,
                )
            else:
                success, message = stream_excel_to_db(
                    uploaded_file,
                    f"Excel: {uploaded_file.name}",
                    progress_bar,
                    status_text,
                )

            if success:
                st.sidebar.success(message)
            else:
                st.sidebar.error(message)
        except Exception as e:
            st.sidebar.error(f"Error reading file: {e}")
        finally:
            del uploaded_file
            gc.collect()

# --- MAIN AREA: FAST DATABASE SEARCH & PAGINATED VIEW ---
total_count = conn.execute("SELECT COUNT(*) FROM substances").fetchone()[0]
st.metric("Total Substances in Database", f"{total_count:,}")

search_query = st.text_input(
    "🔍 Search across all substances by Chemical Name or CAS Number:"
)

if search_query:
    sql = """
        SELECT cas_number AS 'CAS Number',
               chemical_name AS 'Chemical Name',
               status_or_limit AS 'Status / Notes',
               source_url AS 'Source',
               last_updated AS 'Last Updated'
        FROM substances
        WHERE cas_number LIKE ? OR chemical_name LIKE ?
        LIMIT 500
    """
    param = f"%{search_query.strip()}%"
    df_display = pd.read_sql_query(sql, conn, params=(param, param))
    st.caption(f"Showing up to 500 matching results for '{search_query}'.")
else:
    sql = """
        SELECT cas_number AS 'CAS Number',
               chemical_name AS 'Chemical Name',
               status_or_limit AS 'Status / Notes',
               source_url AS 'Source',
               last_updated AS 'Last Updated'
        FROM substances
        LIMIT 500
    """
    df_display = pd.read_sql_query(sql, conn)
    if total_count > 500:
        st.caption(
            "Showing first 500 rows for browser speed. Use the search box above to query all records."
        )

st.dataframe(df_display, use_container_width=True, hide_index=True)
