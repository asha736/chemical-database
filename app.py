import gc
import sqlite3
import openpyxl
import pandas as pd
import requests
import streamlit as st

# --- PAGE CONFIGURATION ---
st.set_page_config(page_title="Chemical Substance Database", layout="wide")
st.title("🧪 High-Volume Chemical & Regulatory Substance Database")


# --- DATABASE SETUP (Optimized SQLite) ---
@st.cache_resource
def get_connection():
    conn = sqlite3.connect("chemicals.db", check_same_thread=False)
    # Speed optimizations for 1M+ row inserts and fast searches
    conn.execute("PRAGMA journal_mode = WAL;")
    conn.execute("PRAGMA synchronous = NORMAL;")
    conn.execute("PRAGMA cache_size = -64000;")  # 64MB cache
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
            if "name" in c or "substance" in c or "chemical" in c
        ),
        None,
    )
    status_idx = next(
        (
            i
            for i, c in enumerate(clean_headers)
            if any(
                k in c
                for k in ["status", "limit", "reason", "category", "list"]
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


def stream_excel_to_db(uploaded_file, progress_bar, status_text):
    """Streams .xlsx rows in chunks so 1,000,000+ rows never overload RAM."""
    wb = openpyxl.load_workbook(
        uploaded_file, read_only=True, data_only=True
    )
    ws = wb.active
    rows_iter = ws.iter_rows(values_only=True)

    try:
        headers = next(rows_iter)
    except StopIteration:
        wb.close()
        return False, "The uploaded Excel file is empty."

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
    source_label = f"Excel: {uploaded_file.name}"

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
            status_text.text(f"Synced {total_processed:,} rows...")

    if batch:
        bulk_upsert_batch(cursor, batch)
        conn.commit()
        total_processed += len(batch)
        batch.clear()

    wb.close()
    gc.collect()
    progress_bar.progress(100)
    return True, f"Successfully synced {total_processed:,} substances."


def stream_csv_to_db(uploaded_file, progress_bar, status_text):
    """Streams .csv files in 50,000-row chunks."""
    cursor = conn.cursor()
    total_processed = 0
    source_label = f"CSV: {uploaded_file.name}"

    for chunk in pd.read_csv(
        uploaded_file, chunksize=50000, dtype=str, keep_default_na=False
    ):
        cas_idx, name_idx, status_idx = detect_columns(chunk.columns)
        if cas_idx is None or name_idx is None:
            return (
                False,
                "Header row must contain 'CAS' and 'Substance/Chemical Name' columns.",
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
            if cas:
                batch.append((cas, name, status, source_label))

        if batch:
            bulk_upsert_batch(cursor, batch)
            conn.commit()
            total_processed += len(batch)
            status_text.text(f"Synced {total_processed:,} rows...")

    gc.collect()
    progress_bar.progress(100)
    return True, f"Successfully synced {total_processed:,} substances."


def fetch_from_url(target_url):
    """Attempts to read HTML tables directly from a public webpage."""
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        response = requests.get(target_url, headers=headers, timeout=20)
        response.raise_for_status()

        tables = pd.read_html(response.text)
        if not tables:
            return (
                False,
                "No readable data tables found. Please use Excel/CSV upload.",
            )

        df = max(tables, key=len)
        cas_idx, name_idx, status_idx = detect_columns(df.columns)
        if cas_idx is None or name_idx is None:
            return (
                False,
                "Web table lacks clear 'CAS' and 'Substance/Name' headers.",
            )

        cursor = conn.cursor()
        batch = []
        for row in df.itertuples(index=False):
            cas = str(row[cas_idx]).strip()
            name = str(row[name_idx]).strip()
            status = (
                str(row[status_idx]).strip() if status_idx is not None else "Listed"
            )
            if cas and cas.lower() != "nan":
                batch.append((cas, name, status, target_url))

        bulk_upsert_batch(cursor, batch)
        conn.commit()
        return True, f"Successfully synced {len(batch):,} substances from URL."

    except Exception as e:
        return (
            False,
            f"Website could not be read automatically ({e}). Use Excel/CSV upload instead.",
        )


# --- SIDEBAR: DATA INGESTION ---
st.sidebar.header("📥 Update Database")

# Option A: URL Sync
st.sidebar.subheader("1. Sync from Official URL")
url_input = st.sidebar.text_input("Paste public webpage URL:")
if st.sidebar.button("Fetch & Update from URL"):
    if url_input:
        with st.spinner("Reading website..."):
            success, message = fetch_from_url(url_input)
            if success:
                st.sidebar.success(message)
            else:
                st.sidebar.error(message)
    else:
        st.sidebar.warning("Please enter a URL first.")

st.sidebar.markdown("---")

# Option B: High-Volume Manual Upload
st.sidebar.subheader("2. Bulk Excel / CSV Upload (1M+ Rows)")
st.sidebar.caption("Tip: .csv uploads 5x faster than .xlsx for 1M+ rows.")
uploaded_file = st.sidebar.file_uploader(
    "Upload .xlsx or .csv", type=["xlsx", "csv"]
)
if uploaded_file is not None:
    if st.sidebar.button("Import File Data"):
        progress_bar = st.sidebar.progress(10)
        status_text = st.sidebar.empty()
        status_text.text("Starting stream import...")
        try:
            if uploaded_file.name.lower().endswith(".csv"):
                success, message = stream_csv_to_db(
                    uploaded_file, progress_bar, status_text
                )
            else:
                success, message = stream_excel_to_db(
                    uploaded_file, progress_bar, status_text
                )

            if success:
                st.sidebar.success(message)
            else:
                st.sidebar.error(message)
        except Exception as e:
            st.sidebar.error(f"Error reading file: {e}")
        finally:
            # Free uploaded file buffer from RAM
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
    st.caption(
        f"Showing up to 500 matching results for '{search_query}'."
    )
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
