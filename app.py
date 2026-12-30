import io
import re
import json
import time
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

# Set how many unique CAS numbers to enrich via PubChem per run (keeps workflow fast)
MAX_PUBCHEM_LOOKUPS = 150

# Verified sources: allowed lists auto-sync; blocked/manual sites skip gracefully unless dropped in manual_lists/
LISTS = {
    "Prop 65": {
        "url": "https://oehha.ca.gov/sites/default/files/media/2025-01/p65chemicalslist.csv",
        "source_page": "https://oehha.ca.gov/proposition-65/proposition-65-list",
        "type": "direct_csv",
        "status": "Warning requirement",
        "exemptions": "Safe Harbor levels (NSRL/MADL) may apply.",
        "deadlines": "Warning obligation typically applies 12 months after official listing date.",
        "stakeholders": "Businesses selling into California, product OEMs, importers, retailers, B2B suppliers",
    },
    "SVHC": {
        "url": "https://echa.europa.eu/candidate-list-table",
        "source_page": "https://echa.europa.eu/candidate-list-table",
        "type": "echa_playwright",
        "status": "Declarable / reportable",
        "exemptions": "Articles <0.1% w/w threshold; check specific dossier for derogations.",
        "deadlines": "Article 33 communication & SCIP notification apply immediately upon listing.",
        "stakeholders": "EU manufacturers, importers, article suppliers, OEMs, Tier 1/2 suppliers",
    },
    "Annex XIV": {
        "url": "https://echa.europa.eu/authorisation-list",
        "source_page": "https://echa.europa.eu/authorisation-list",
        "type": "echa_playwright",
        "status": "Authorisation required",
        "exemptions": "Specific R&D/intermediate exemptions; authorised uses allowed until review date.",
        "deadlines": "Check ECHA Authorisation List for substance-specific sunset date.",
        "stakeholders": "EU manufacturers, importers, downstream users, authorisation holders",
    },
    "Annex XVII": {
        "url": "https://echa.europa.eu/substances-restricted-under-reach",
        "source_page": "https://echa.europa.eu/substances-restricted-under-reach",
        "type": "echa_playwright",
        "status": "Confirmed restriction / prohibition",
        "exemptions": "Refer to entry-specific conditions and derogations in REACH Annex XVII.",
        "deadlines": "Compliance required by entry-specific effective date.",
        "stakeholders": "EU manufacturers, importers, formulators, article producers, OEMs",
    },
    # Blocked/manual-only sites: skipped automatically without error, loaded if file exists in manual_lists/
    "GADSL": {
        "url": "https://www.gadsl.org/",
        "source_page": "https://www.gadsl.org/",
        "type": "manual_only",
        "status": "Declarable / reportable",
        "exemptions": "0.1% w/w reporting threshold (or lower if specified); check GADSL use notes.",
        "deadlines": "Annual GADSL reference list update applies to automotive declarations.",
        "stakeholders": "Automotive OEMs, Tier 1/2/3 suppliers, IMDS declarants",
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
    cols = [
        "CAS_Number", "Name", "EC_Number", "List_Code", "Status",
        "Date", "Exemptions", "Deadlines", "Affected_Stakeholders", "URL",
    ]
    if df is None or df.empty:
        return pd.DataFrame(columns=cols)

    name_col = find_col(
        df.columns,
        ["preferred_substance_name", "substance name", "chemical name", "chemical", "substance", "chemname", "name"],
    )
    cas_col = find_col(df.columns, ["cas_number", "cas no", "casrn", "cas#", "#cas", "cas"])
    ec_col = find_col(df.columns, ["ec_number", "ec no", "einecs", "ec"])
    date_col = find_col(
        df.columns,
        ["sunset date", "date listed", "date of inclusion", "latest_update", "last revised", "date"],
    )
    if not name_col:
        name_col = df.columns[0]

    meta = LISTS[list_code]
    rows = []
    for _, r in df.iterrows():
        name = clean_str(r[name_col])
        if not name or name.lower() in ("nan", "none"):
            continue
        rows.append({
            "CAS_Number": norm_cas(r[cas_col]) if cas_col else "",
            "Name": name,
            "EC_Number": norm_ec(r[ec_col]) if ec_col else "",
            "List_Code": list_code,
            "Status": meta["status"],
            "Date": clean_str(r[date_col]) if date_col else "",
            "Exemptions": meta["exemptions"],
            "Deadlines": meta["deadlines"],
            "Affected_Stakeholders": meta["stakeholders"],
            "URL": meta["source_page"],
        })
    return pd.DataFrame(rows, columns=cols)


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
        page.wait_for_timeout(4000)

        # Try clicking ECHA's Export button first (Excel/CSV)
        export_btn = page.locator("a:has-text('Export'), button:has-text('Export')").first
        if export_btn.count() > 0:
            try:
                with page.expect_download(timeout=25000) as dl_info:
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

        # Fallback: extract visible HTML table
        html = page.content()
        tables = pd.read_html(io.StringIO(html))
        if tables:
            best = max(tables, key=len)
            return standardize_df(best, code)
    finally:
        context.close()
    return pd.DataFrame()


def load_manual_file(code):
    key = code.lower().replace(" ", "_")
    for p in MANUAL_DIR.iterdir():
        if not p.is_file():
            continue
        if key in p.stem.lower().replace(" ", "_"):
            if p.suffix.lower() == ".csv":
                return standardize_df(pd.read_csv(p, dtype=str, on_bad_lines="skip"), code)
            if p.suffix.lower() in (".xlsx", ".xls"):
                xls = pd.ExcelFile(p)
                sheet = "Master_by_CAS" if "Master_by_CAS" in xls.sheet_names else xls.sheet_names[0]
                return standardize_df(pd.read_excel(xls, sheet_name=sheet, dtype=str), code)
    return pd.DataFrame()


def _extract_pubchem_strings(node, out):
    if isinstance(node, dict):
        swm = node.get("StringWithMarkup")
        if isinstance(swm, list):
            for x in swm:
                s = x.get("String", "")
                if isinstance(s, str) and len(s.strip()) > 10:
                    out.append(re.sub(r"\s+", " ", s).strip())
        for k in ("Information", "Section", "Value"):
            if k in node:
                _extract_pubchem_strings(node[k], out)
    elif isinstance(node, list):
        for item in node:
            _extract_pubchem_strings(item, out)


def fetch_pubchem_uses(cas):
    try:
        r1 = requests.get(
            f"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{cas}/cids/JSON",
            headers={"User-Agent": UA},
            timeout=10,
        )
        if not r1.ok:
            return ""
        cids = r1.json().get("IdentifierList", {}).get("CID", [])
        if not cids:
            return ""
        r2 = requests.get(
            f"https://pubchem.ncbi.nlm.nih.gov/rest/pug_view/data/compound/{cids[0]}/JSON?heading=Use+and+Manufacturing",
            headers={"User-Agent": UA},
            timeout=10,
        )
        if not r2.ok:
            return ""
        out = []
        _extract_pubchem_strings(r2.json().get("Record", {}), out)
        uniq = list(dict.fromkeys(out))[:2]
        return " | ".join(uniq)[:500]
    except Exception:
        return ""


def merge_one_row_per_cas(all_dfs):
    if not all_dfs:
        return pd.DataFrame()
    combined = pd.concat(all_dfs, ignore_index=True)
    with_cas = combined[combined["CAS_Number"].astype(str).str.strip() != ""].copy()
    if with_cas.empty:
        return pd.DataFrame()

    def join_uniq(series, sep=", "):
        vals = [str(v).strip() for v in series if str(v).strip()]
        return sep.join(dict.fromkeys(vals))

    merged = (
        with_cas.groupby("CAS_Number", as_index=False)
        .agg(
            Preferred_Substance_Name=("Name", "first"),
            EC_Number=("EC_Number", lambda s: join_uniq(s, ", ")),
            Regulations=("List_Code", lambda s: join_uniq(s, ", ")),
            Regulatory_Status_Summary=("Status", lambda s: join_uniq(s, "; ")),
            Latest_Update=("Date", "max"),
            Other_Names=("Name", lambda s: join_uniq(s, " | ")),
            Exemptions=("Exemptions", lambda s: join_uniq(s, " ")),
            Deadlines=("Deadlines", lambda s: join_uniq(s, " ")),
            Affected_Stakeholders=("Affected_Stakeholders", lambda s: join_uniq(s, " | ")),
            Regulation_URLs=("URL", lambda s: join_uniq(s, " | ")),
        )
    )

    # Pre-load existing Common_Applications from previous CSV so we don't re-fetch every time
    prev_apps = {}
    prev_csv = OUT_DIR / "Master_by_CAS_synced.csv"
    if prev_csv.exists():
        try:
            old_df = pd.read_csv(prev_csv, dtype=str)
            if "CAS_Number" in old_df.columns and "Common_Applications" in old_df.columns:
                prev_apps = dict(zip(old_df["CAS_Number"].fillna(""), old_df["Common_Applications"].fillna("")))
        except Exception:
            pass

    apps = []
    lookups = 0
    for cas in merged["CAS_Number"]:
        existing = prev_apps.get(cas, "")
        if existing:
            apps.append(existing)
        elif lookups < MAX_PUBCHEM_LOOKUPS:
            apps.append(fetch_pubchem_uses(cas))
            lookups += 1
            time.sleep(0.15)
        else:
            apps.append("")
    merged["Common_Applications"] = apps

    merged.rename(
        columns={
            "EC_Number": "EC_Number(s)",
            "Regulations": "Regulations (badges)",
            "Other_Names": "Other_Names [list]",
            "Regulation_URLs": "Regulation_URLs_and_Official_Links",
        },
        inplace=True,
    )
    return merged


def main():
    report = {"date": TODAY, "lists": {}}
    collected = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        for code, meta in LISTS.items():
            df = pd.DataFrame()
            status = "skipped"
            detail = "Skipped (manual/blocked site)."

            # Use manual file if dropped in manual_lists/
            manual_df = load_manual_file(code)
            if not manual_df.empty:
                df = manual_df
                status = "manual_loaded"
                detail = f"Loaded {len(df)} rows from manual_lists/"
            elif meta["type"] == "manual_only":
                status = "skipped"
                detail = "Site blocks automation; skipped cleanly (add file to manual_lists/ if needed)."
            else:
                try:
                    if meta["type"] == "direct_csv":
                        df = fetch_direct_csv(code, meta["url"])
                        status = "ok" if not df.empty else "empty"
                        detail = f"Downloaded {len(df)} rows directly."
                    elif meta["type"] == "echa_playwright":
                        df = fetch_echa_via_playwright(browser, code, meta["url"])
                        status = "ok" if not df.empty else "blocked"
                        detail = (
                            f"Extracted {len(df)} rows via Playwright."
                            if not df.empty
                            else "Blocked or no table found; skipped cleanly."
                        )
                except Exception as e:
                    status = "skipped_error"
                    detail = f"Skipped due to error: {e}"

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
