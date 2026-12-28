Python
import io
import os
import re
import json
import datetime
from pathlib import Path
import requests
import pandas as pd
from playwright.sync_api import sync_playwright

OUT_DIR = Path("output")
RAW_DIR = Path("raw_downloads")
MANUAL_DIR = Path("manual_lists")
for d in (OUT_DIR, RAW_DIR, MANUAL_DIR):
    d.mkdir(parents=True, exist_ok=True)

TODAY = datetime.date.today().isoformat()
UA = (
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36"
)

# All 16 official regulatory lists matching your Cloudflare Worker v0.3
LISTS = {
    "SVHC": {
        "url": "https://echa.europa.eu/candidate-list-table",
        "type": "echa_table",
        "status": "Declarable / reportable",
    },
    "Annex XIV": {
        "url": "https://echa.europa.eu/authorisation-list",
        "type": "echa_table",
        "status": "Authorisation required",
    },
    "Annex XVII": {
        "url": "https://echa.europa.eu/substances-restricted-under-reach",
        "type": "echa_table",
        "status": "Confirmed restriction / prohibition",
    },
    "Prop 65": {
        "url": "https://oehha.ca.gov/sites/default/files/media/2025-01/p65chemicalslist.csv",
        "type": "direct_csv",
        "status": "Warning requirement",
    },
    "GADSL": {
        "url": "https://www.gadsl.org/",
        "type": "manual_or_link",
        "status": "Declarable / reportable",
    },
    "EU POPs": {
        "url": "https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=CELEX%3A32019R1021",
        "type": "manual_or_link",
        "status": "Confirmed restriction / prohibition",
    },
    "Stockholm POPs": {
        "url": "https://www.pops.int/",
        "type": "manual_or_link",
        "status": "Confirmed restriction / prohibition",
    },
    "EU RoHS": {
        "url": "https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=CELEX%3A32011L0065",
        "type": "manual_or_link",
        "status": "Confirmed restriction / prohibition",
    },
    "PPWR SoC": {
        "url": "https://eur-lex.europa.eu/eli/reg/2025/40/oj",
        "type": "manual_or_link",
        "status": "Harmonised classification",
    },
    "EU SRR": {
        "url": "https://eur-lex.europa.eu/eli/reg/2013/1257/oj",
        "type": "manual_or_link",
        "status": "Confirmed restriction / prohibition",
    },
    "EU ODS": {
        "url": "https://eur-lex.europa.eu/eli/reg/2024/590/oj",
        "type": "manual_or_link",
        "status": "Confirmed restriction / prohibition",
    },
    "Canada PCTSR": {
        "url": "https://laws-lois.justice.gc.ca/eng/regulations/SOR-2025-270/",
        "type": "manual_or_link",
        "status": "Confirmed restriction / prohibition",
    },
    "China REE": {
        "url": "https://english.mofcom.gov.cn/Policies/AnnouncementsOrders/art/2025/art_0dd87cbee7b045bf93fabe6ab2faceee.html",
        "type": "manual_or_link",
        "status": "Export control / licence required",
    },
    "EU PFAS": {
        "url": "https://echa.europa.eu/hot-topics/perfluoroalkyl-chemicals-pfas",
        "type": "manual_or_link",
        "status": "Declarable / under monitoring",
    },
    "TSCA Inv": {
        "url": "https://www.epa.gov/tsca-inventory",
        "type": "epa_tsca",
        "status": "Inventory listed",
    },
    "TSCA PMN": {
        "url": "https://www.epa.gov/tsca-inventory",
        "type": "epa_tsca",
        "status": "Confidential PMN listed",
    },
}

CAS_RE = re.compile(r"\b(\d{2,7}-\d{2}-\d)\b")
EC_RE = re.compile(r"\b(\d{3}-\d{3}-\d)\b")


def norm_cas(val):
    if pd.isna(val):
        return ""
    m = CAS_RE.search(str(val))
    return m.group(1) if m else ""


def norm_ec(val):
    if pd.isna(val):
        return ""
    m = EC_RE.search(str(val))
    return m.group(1) if m else ""


def clean_str(val):
    if pd.isna(val):
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def find_col(cols, candidates):
    lo = {str(c).strip().lower(): c for c in cols}
    for cand in candidates:
        if cand in lo:
            return lo[cand]
    for k, orig in lo.items():
        if any(cand in k for cand in candidates):
            return orig
    return None


def standardize_df(df, list_code):
    if df is None or df.empty:
        return pd.DataFrame(columns=["CAS_Number", "Name", "EC_Number", "List_Code", "Status", "Date", "URL"])
    name_col = find_col(df.columns, ["preferred_substance_name", "substance name", "chemical name", "chemical", "substance", "chemname", "name"])
    cas_col = find_col(df.columns, ["cas_number", "cas no", "casrn", "cas#", "#cas", "cas"])
    ec_col = find_col(df.columns, ["ec_number", "ec no", "einecs", "ec"])
    date_col = find_col(df.columns, ["date listed", "date of inclusion", "latest_update", "last revised", "date"])
    if not name_col:
        name_col = df.columns[0]

    rows = []
    meta = LISTS[list_code]
    for _, r in df.iterrows():
        name = clean_str(r[name_col])
        if not name or name.lower() in ("nan", "none"):
            continue
        cas = norm_cas(r[cas_col]) if cas_col else ""
        ec = norm_ec(r[ec_col]) if ec_col else ""
        dt = clean_str(r[date_col]) if date_col else ""
        rows.append({
            "CAS_Number": cas,
            "Name": name,
            "EC_Number": ec,
            "List_Code": list_code,
            "Status": meta["status"],
            "Date": dt,
            "URL": meta["url"],
        })
    return pd.DataFrame(rows)


def fetch_direct_csv(code, url):
    r = requests.get(url, headers={"User-Agent": UA}, timeout=60)
    r.raise_for_status()
    raw_path = RAW_DIR / f"{code.replace(' ', '_')}.csv"
    raw_path.write_bytes(r.content)
    df = pd.read_csv(io.BytesIO(r.content), dtype=str, on_bad_lines="skip")
    return standardize_df(df, code)


def fetch_echa_via_playwright(browser, code, url):
    context = browser.new_context(user_agent=UA, accept_downloads=True)
    page = context.new_page()
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(3000)

        # Try clicking ECHA's export button if present
        export_btn = page.locator("a:has-text('Export'), button:has-text('Export')").first
        if export_btn.count() > 0:
            try:
                with page.expect_download(timeout=20000) as dl_info:
                    export_btn.click()
                dl = dl_info.value
                dest = RAW_DIR / f"{code.replace(' ', '_')}_{dl.suggested_filename}"
                dl.save_as(str(dest))
                if dest.suffix.lower() in (".xlsx", ".xls"):
                    df = pd.read_excel(dest, dtype=str)
                else:
                    df = pd.read_csv(dest, dtype=str, sep=None, engine="python", on_bad_lines="skip")
                return standardize_df(df, code)
            except Exception:
                pass

        # Fallback: parse visible HTML table
        html = page.content()
        tables = pd.read_html(io.StringIO(html))
        if tables:
            best = max(tables, key=lambda t: len(t))
            return standardize_df(best, code)
    finally:
        context.close()
    return pd.DataFrame()


def load_manual_file(code):
    # Matches any file in manual_lists/ whose filename contains the list code
    key = code.lower().replace(" ", "_")
    for p in MANUAL_DIR.iterdir():
        if not p.is_file():
            continue
        pname = p.stem.lower().replace(" ", "_")
        if key in pname:
            if p.suffix.lower() == ".csv":
                return standardize_df(pd.read_csv(p, dtype=str, on_bad_lines="skip"), code)
            if p.suffix.lower() in (".xlsx", ".xls"):
                xls = pd.ExcelFile(p)
                sheet = "Master_by_CAS" if "Master_by_CAS" in xls.sheet_names else xls.sheet_names[0]
                return standardize_df(pd.read_excel(xls, sheet_name=sheet, dtype=str), code)
    return pd.DataFrame()


def merge_one_row_per_cas(all_dfs):
    if not all_dfs:
        return pd.DataFrame()
    combined = pd.concat(all_dfs, ignore_index=True)
    with_cas = combined[combined["CAS_Number"].astype(str).str.strip() != ""].copy()
    if with_cas.empty:
        return pd.DataFrame()

    def join_uniq(series):
        vals = [str(v).strip() for v in series if str(v).strip()]
        return ", ".join(dict.fromkeys(vals))

    merged = (
        with_cas.groupby("CAS_Number", as_index=False)
        .agg(
            Preferred_Substance_Name=("Name", "first"),
            EC_Number=("EC_Number", join_uniq),
            Regulations=("List_Code", join_uniq),
            Regulatory_Status_Summary=("Status", lambda s: "; ".join(dict.fromkeys([str(v).strip() for v in s if str(v).strip()]))),
            Latest_Update=("Date", "max"),
            Other_Names=("Name", lambda s: " | ".join(dict.fromkeys([str(v).strip() for v in s if str(v).strip()]))),
            Regulation_URLs=("URL", lambda s: " | ".join(dict.fromkeys([str(v).strip() for v in s if str(v).strip()]))),
        )
    )
    merged.rename(columns={"EC_Number": "EC_Number(s)", "Regulations": "Regulations (badges)", "Other_Names": "Other_Names [list]", "Regulation_URLs": "Regulation_URLs_and_Official_Links"}, inplace=True)
    return merged


def main():
    report = {"date": TODAY, "lists": {}}
    collected = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        for code, meta in LISTS.items():
            df = pd.DataFrame()
            status = "manual"
            detail = "No direct auto-download configured; drop file into manual_lists/."

            # 1) Prefer manual override file if user placed one in manual_lists/
            manual_df = load_manual_file(code)
            if not manual_df.empty:
                df = manual_df
                status = "manual_loaded"
                detail = f"Loaded {len(df)} rows from manual_lists/"
            else:
                try:
                    if meta["type"] == "direct_csv":
                        df = fetch_direct_csv(code, meta["url"])
                        status = "ok"
                        detail = f"Downloaded {len(df)} rows directly."
                    elif meta["type"] == "echa_table":
                        df = fetch_echa_via_playwright(browser, code, meta["url"])
                        status = "ok" if not df.empty else "blocked"
                        detail = f"Extracted {len(df)} rows via Playwright." if not df.empty else "No rows extracted (may be bot-blocked)."
                    elif meta["type"] == "epa_tsca":
                        status = "manual"
                        detail = "Upload TSCA CSV into manual_lists/ (too large for HTML scraping)."
                except Exception as e:
                    status = "error"
                    detail = str(e)

            if not df.empty:
                collected.append(df)
                df.to_csv(OUT_DIR / f"list_{code.replace(' ', '_')}.csv", index=False)

            report["lists"][code] = {"status": status, "rows": int(len(df)), "detail": detail}
            print(f"[{code}] {status}: {detail}")
        browser.close()

    merged = merge_one_row_per_cas(collected)
    out_csv = OUT_DIR / "Master_by_CAS_synced.csv"
    merged.to_csv(out_csv, index=False)
    report["total_unique_cas"] = int(len(merged))

    (OUT_DIR / "sync_report.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    print(f"\nSaved {len(merged)} unique CAS rows to {out_csv}")


if __name__ == "__main__":
    main()
