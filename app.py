import io
import json
import re
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path

import gdown
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl.worksheet.datavalidation import DataValidation
from rapidfuzz import fuzz
from shapely import wkt
from shapely.geometry import Point, shape
from shapely.prepared import prep

# -----------------------------------------------------------------------------
# App Configuration & Google Drive / Sheets Sources
# -----------------------------------------------------------------------------
st.set_page_config(page_title="OpenRice Reconciliation Portal", layout="wide")
st.title("OpenRice & Salesforce Data Matching Portal")

BASE_DIR = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / "output"
SCRIPT_PATH = BASE_DIR / "openrice_daily.py"

# Google Drive Folder ID for Past Output Records
PAST_OUTPUT_GDRIVE_FOLDER_ID = "1e2Z_RxF4T6ll89Y7ZuOVTI2T-GGA4KJQ"
PAST_OUTPUT_GDRIVE_URL = f"https://drive.google.com/drive/folders/{PAST_OUTPUT_GDRIVE_FOLDER_ID}"

# Google Sheets CSV Export URLs
AREA_POLYGON_GSHEET_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1jpXdwOEUp9R3VT68CO3lpXAo9-dfvZCdt7jcFRDS-R4/export?format=csv&gid=0"
)
CUISINE_DICT_GSHEET_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1E_JVJ2VJg5UGyUfInhkA6BswML7ml-fUWTNTg2lan0I/export?format=csv&gid=0"
)

REPORT_DOWNLOAD_URL = (
    "https://deliveryhero.lightning.force.com/lightning/r/Report/"
    "00ObO000008F6tJUAS/view?queryScope=userFolders"
)

# Initialize Session State
if "uploaded_df" not in st.session_state:
    st.session_state.uploaded_df = None
if "scraped_df" not in st.session_state:
    st.session_state.scraped_df = None
if "matched_master_df" not in st.session_state:
    st.session_state.matched_master_df = None
if "checked_master_df" not in st.session_state:
    st.session_state.checked_master_df = None


# -----------------------------------------------------------------------------
# Helper Functions: Cell Sanitization, Bracket Removal & Chinese Extraction
# -----------------------------------------------------------------------------
def clean_str(val) -> str:
    """Returns a clean stripped string, converting None, NaN, or 'nan' to an empty string."""
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return "" if s.lower() == "nan" else s


def remove_bracketed_text(text: str) -> str:
    """Removes content inside (), [], （）, and 【】 for cleaner matching."""
    s = clean_str(text)
    if not s:
        return ""
    cleaned = re.sub(r"\([^)]*\)|\[[^\]]*\]|（[^）]*）|【[^】]*】", " ", s)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    return cleaned if cleaned else s


def extract_chinese(text: str) -> str:
    """Removes brackets and isolates CJK Chinese characters."""
    clean = remove_bracketed_text(text)
    if not clean:
        return ""
    chinese_chars = re.findall(r"[\u4e00-\u9fff\u3400-\u4dbf]", clean)
    return "".join(chinese_chars)


@st.cache_resource(ttl=3600)
def load_area_polygons(gsheet_url: str):
    """Loads and pre-indexes polygons from Google Sheets using Shapely prep()."""
    try:
        poly_df = pd.read_csv(gsheet_url)
    except Exception as e:
        st.warning(f"Could not load Area Polygon Google Sheet: {e}")
        return []

    if poly_df.empty:
        return []

    cols_lower = {col.lower().strip(): col for col in poly_df.columns}
    dist_col = cols_lower.get("district") or cols_lower.get("district_name") or poly_df.columns[0]
    area_col = cols_lower.get("area") or cols_lower.get("area_name") or cols_lower.get("sub_district") or poly_df.columns[1]
    geom_col = cols_lower.get("polygon") or cols_lower.get("geometry") or cols_lower.get("wkt") or poly_df.columns[-1]

    loaded_polygons = []
    for _, row in poly_df.iterrows():
        raw_geom = str(row[geom_col]).strip()
        try:
            if raw_geom.upper().startswith(("POLYGON", "MULTIPOLYGON")):
                geom = wkt.loads(raw_geom)
            elif raw_geom.startswith("{"):
                geom = shape(json.loads(raw_geom))
            else:
                continue

            loaded_polygons.append({
                "district": str(row[dist_col]).strip(),
                "area": str(row[area_col]).strip(),
                "prep_geom": prep(geom),
            })
        except Exception:
            continue
    return loaded_polygons


def find_district_and_area(lat, lng, polygons_data):
    """Identifies (District, Area) for a given coordinate pair using point-in-polygon."""
    try:
        lat_f = float(lat)
        lng_f = float(lng)
        pt = Point(lng_f, lat_f)
    except (ValueError, TypeError):
        return "", ""

    for item in polygons_data:
        if item["prep_geom"].contains(pt):
            return item["district"], item["area"]
    return "", ""


@st.cache_data(ttl=3600)
def load_cuisine_dictionary(gsheet_url: str) -> dict:
    """Loads OpenRice cuisine -> Salesforce category mapping dictionary from Google Sheets."""
    try:
        df = pd.read_csv(gsheet_url)
    except Exception as e:
        st.warning(f"Could not load Cuisine Dictionary Google Sheet: {e}")
        return {}

    if df.empty:
        return {}

    cols_lower = {col.lower().strip(): col for col in df.columns}
    cuisine_col = (
        cols_lower.get("openrice_cuisine")
        or cols_lower.get("cuisine")
        or cols_lower.get("cuisine_type")
        or cols_lower.get("openrice cuisine")
        or df.columns[0]
    )
    cat_col = (
        cols_lower.get("sf_category")
        or cols_lower.get("category")
        or cols_lower.get("sf category")
        or cols_lower.get("salesforce_category")
        or df.columns[min(1, len(df.columns) - 1)]
    )

    mapping = {}
    for _, r in df.iterrows():
        key = str(r[cuisine_col]).strip().lower()
        val = str(r[cat_col]).strip()
        if key and val and key != "nan":
            mapping[key] = val
    return mapping


def get_first_cuisine(raw_cuisine: str) -> str:
    """Extracts the first cuisine from strings, lists, or delimited values."""
    if not raw_cuisine or pd.isna(raw_cuisine):
        return ""
    raw_str = str(raw_cuisine).strip()
    if raw_str.startswith("[") and raw_str.endswith("]"):
        raw_str = re.sub(r"[\[\]'\"']", "", raw_str)
    parts = re.split(r"[,/|;、，]", raw_str)
    for p in parts:
        cleaned = p.strip()
        if cleaned:
            return cleaned
    return ""


@st.cache_data(ttl=1800)
def fetch_gdrive_poi_index(folder_url: str) -> dict:
    """Downloads CSV snapshots from the public Google Drive folder and indexes by poi_id."""
    poi_index = {}
    try:
        with tempfile.TemporaryDirectory() as tmp_dir:
            gdown.download_folder(url=folder_url, output=tmp_dir, quiet=True, use_cookies=False)
            csv_files = sorted(Path(tmp_dir).rglob("openrice_hk_*.csv"))
            for p in csv_files:
                try:
                    df = pd.read_csv(p, dtype=str).fillna("")
                    poi_col = next((c for c in df.columns if c.lower().strip() in ["poi_id", "id", "poi"]), None)
                    if poi_col:
                        for _, row in df.iterrows():
                            pid = str(row[poi_col]).strip()
                            if pid:
                                poi_index[pid] = row.to_dict()
                except Exception:
                    continue
    except Exception as e:
        st.warning(f"Could not sync past output records from Google Drive folder: {e}")
    return poi_index


def build_scraped_poi_index() -> dict:
    """Builds an index of scraped records from Google Drive, local output/, and active session."""
    # 1. Fetch historical records from Google Drive folder
    poi_index = dict(fetch_gdrive_poi_index(PAST_OUTPUT_GDRIVE_URL))

    # 2. Overlay any local output/ CSVs if running locally
    if OUTPUT_DIR.exists():
        csv_files = sorted(OUTPUT_DIR.glob("openrice_hk_*.csv"))
        for p in csv_files:
            try:
                df = pd.read_csv(p, dtype=str).fillna("")
                poi_col = next((c for c in df.columns if c.lower().strip() in ["poi_id", "id", "poi"]), None)
                if poi_col:
                    for _, row in df.iterrows():
                        pid = str(row[poi_col]).strip()
                        if pid:
                            poi_index[pid] = row.to_dict()
            except Exception:
                continue

    # 3. Overlay current active session DataFrame
    if st.session_state.scraped_df is not None:
        df_mem = st.session_state.scraped_df.copy().fillna("")
        poi_col = next((c for c in df_mem.columns if c.lower().strip() in ["poi_id", "id", "poi"]), None)
        if poi_col:
            for _, row in df_mem.iterrows():
                pid = str(row[poi_col]).strip()
                if pid:
                    poi_index[pid] = row.to_dict()

    return poi_index


# -----------------------------------------------------------------------------
# STEP 1: Load OpenRice Scraped Data
# -----------------------------------------------------------------------------
st.subheader("Step 1: Load OpenRice Scraped Data")
col_info, col_drive_link = st.columns([3, 1])
with col_info:
    st.info("The application automatically filters for **new restaurants only** (excluding records with a `previous_scraped_date`).")
with col_drive_link:
    st.link_button("Open Past Outputs (Drive)", url=PAST_OUTPUT_GDRIVE_URL, use_container_width=True)

tab_cloud_upload, tab_local_run = st.tabs(["Upload Scraped CSV (Online / Cloud)", "Run Local Scraper Script"])

with tab_cloud_upload:
    scraped_csv_upload = st.file_uploader(
        "Upload your daily OpenRice CSV (`openrice_hk_new_YYYY-MM-DD.csv` or full snapshot)",
        type=["csv"],
        key="scraped_csv_uploader",
    )
    if st.button("Load Scraped CSV", type="primary"):
        if scraped_csv_upload is not None:
            try:
                raw_sc_df = pd.read_csv(scraped_csv_upload).fillna("")
                if "previous_scraped_date" in raw_sc_df.columns:
                    mask_new = raw_sc_df["previous_scraped_date"].astype(str).str.strip().isin(["", "nan", "None"])
                    filtered_sc_df = raw_sc_df[mask_new].copy()
                    st.info(
                        f"Filtered {len(filtered_sc_df):,} new records "
                        f"(excluded {len(raw_sc_df) - len(filtered_sc_df):,} previously seen records)."
                    )
                    st.session_state.scraped_df = filtered_sc_df
                else:
                    st.session_state.scraped_df = raw_sc_df
                    st.success(f"Loaded {len(raw_sc_df):,} scraped restaurants.")
            except Exception as e:
                st.error(f"Error reading uploaded OpenRice CSV: {e}")
        else:
            st.warning("Please select an OpenRice CSV file first.")

with tab_local_run:
    st.caption("Use this option only when running locally on a machine with Playwright/browser drivers installed.")
    if st.button("Run Daily OpenRice Agent"):
        if not SCRIPT_PATH.exists():
            st.error(f"Scraper script not found at: {SCRIPT_PATH.resolve()}")
        else:
            with st.spinner("Running openrice_daily.py (scraping & diffing)... Check terminal console for output."):
                process = subprocess.run([sys.executable, str(SCRIPT_PATH)], capture_output=True, text=True)

            if process.returncode != 0:
                st.error("Scraper encountered an error during execution.")
                with st.expander("View Script Error Log"):
                    st.code(process.stderr or process.stdout)
            else:
                today_str = datetime.now(timezone.utc).strftime("%Y-%m-%d")
                new_csv_path = OUTPUT_DIR / f"openrice_hk_new_{today_str}.csv"
                full_csv_path = OUTPUT_DIR / f"openrice_hk_{today_str}.csv"

                loaded_df = None
                if new_csv_path.exists():
                    loaded_df = pd.read_csv(new_csv_path).fillna("")
                    st.success(f"Loaded {len(loaded_df):,} newly added restaurants from `{new_csv_path.name}`.")
                elif full_csv_path.exists():
                    raw_full_df = pd.read_csv(full_csv_path).fillna("")
                    if "previous_scraped_date" in raw_full_df.columns:
                        mask_new = raw_full_df["previous_scraped_date"].astype(str).str.strip().isin(["", "nan", "None"])
                        loaded_df = raw_full_df[mask_new].copy()
                        st.info(
                            f"Filtered {len(loaded_df):,} new records from `{full_csv_path.name}` "
                            f"(excluded {len(raw_full_df) - len(loaded_df):,} previously seen records)."
                        )
                    else:
                        loaded_df = raw_full_df
                        st.warning(f"No previous date column found. Loaded all {len(loaded_df):,} records.")
                else:
                    st.error("Neither the daily diff nor snapshot file was found in the output directory.")

                st.session_state.scraped_df = loaded_df

if st.session_state.scraped_df is not None:
    with st.expander(f"Preview New Scraped Records ({len(st.session_state.scraped_df):,} rows)"):
        st.dataframe(st.session_state.scraped_df.head(10), use_container_width=True)

st.divider()


# -----------------------------------------------------------------------------
# STEP 2: Download Salesforce Account Report Link
# -----------------------------------------------------------------------------
st.subheader("Step 2: Download Internal Salesforce Report")
col_btn, col_desc = st.columns([1, 4])
with col_btn:
    st.link_button("Download Report Link", url=REPORT_DOWNLOAD_URL, use_container_width=True)
with col_desc:
    st.caption("Click to trigger the download of your current internal accounts CSV from Salesforce.")

st.divider()


# -----------------------------------------------------------------------------
# STEP 3: Upload Salesforce Account Report
# -----------------------------------------------------------------------------
st.subheader("Step 3: Upload Salesforce Account Report")
uploaded_file = st.file_uploader("Select your internal accounts CSV", type=["csv"], key="sf_csv_uploader")

if st.button("Upload All Account Data", type="primary"):
    if uploaded_file is not None:
        try:
            st.session_state.uploaded_df = pd.read_csv(uploaded_file).fillna("")
            st.success(f"Loaded {len(st.session_state.uploaded_df):,} accounts from uploaded CSV.")
        except Exception as e:
            st.error(f"Error reading uploaded CSV: {e}")
    else:
        st.warning("Please select a CSV file before clicking upload.")

if st.session_state.uploaded_df is not None:
    with st.expander(f"Preview Uploaded Salesforce Records ({len(st.session_state.uploaded_df):,} rows)"):
        st.dataframe(st.session_state.uploaded_df.head(10), use_container_width=True)

st.divider()


# -----------------------------------------------------------------------------
# STEP 4: Similarity Matching (Unscraped OpenRice Base vs SF Accounts)
# -----------------------------------------------------------------------------
st.subheader("Step 4: Similarity Matching")

if st.session_state.uploaded_df is not None and st.session_state.scraped_df is not None:
    scraped_source_df = st.session_state.scraped_df.copy()
    if "previous_scraped_date" in scraped_source_df.columns:
        unseen_mask = scraped_source_df["previous_scraped_date"].astype(str).str.strip().isin(["", "nan", "None"])
        scraped_source_df = scraped_source_df[unseen_mask].copy()

    if len(scraped_source_df) == 0:
        st.warning("No new restaurants found to process (all records in this dataset have already been scraped previously).")
    else:
        up_cols = list(st.session_state.uploaded_df.columns)
        sc_cols = list(scraped_source_df.columns)

        sc_name_idx = sc_cols.index("name") if "name" in sc_cols else 0
        sc_local_idx = sc_cols.index("local_name") if "local_name" in sc_cols else min(1, len(sc_cols) - 1)
        sc_addr_en_idx = sc_cols.index("address_en") if "address_en" in sc_cols else min(2, len(sc_cols) - 1)

        sc_addr_zh_candidates = [
            c for c in sc_cols if c.lower() in ["address_zh", "address_local", "address_cn", "local_address", "address_chi"]
        ]
        sc_addr_zh_col_name = sc_addr_zh_candidates[0] if sc_addr_zh_candidates else None
        sc_addr_zh_idx = sc_cols.index(sc_addr_zh_col_name) if sc_addr_zh_col_name else min(3, len(sc_cols) - 1)

        sf_name_idx = up_cols.index("Account Name") if "Account Name" in up_cols else 0
        sf_local_idx = up_cols.index("Local Account Name") if "Local Account Name" in up_cols else min(1, len(up_cols) - 1)
        sf_addr_idx = up_cols.index("XAL AddressLine") if "XAL AddressLine" in up_cols else min(2, len(up_cols) - 1)

        sf_grid_candidates = [c for c in up_cols if "grid" in c.lower().strip()]
        sf_grid_col_name = sf_grid_candidates[0] if sf_grid_candidates else None
        sf_grid_idx = up_cols.index(sf_grid_col_name) if sf_grid_col_name else min(3, len(up_cols) - 1)

        col1, col2 = st.columns(2)
        with col1:
            st.markdown(f"**Base: New OpenRice Restaurants ({len(scraped_source_df):,} records)**")
            name_sc_col = st.selectbox("Scraped Restaurant Name (EN / Main)", sc_cols, index=sc_name_idx)
            local_sc_col = st.selectbox("Scraped Restaurant Name (ZH / Local)", sc_cols, index=sc_local_idx)
            addr_en_sc_col = st.selectbox("Scraped Restaurant Address (EN)", sc_cols, index=sc_addr_en_idx)
            addr_zh_sc_col = st.selectbox("Scraped Restaurant Address (ZH)", sc_cols, index=sc_addr_zh_idx)

        with col2:
            st.markdown("**Candidate: Uploaded SF Columns**")
            name_up_col = st.selectbox("SF Account Name (EN)", up_cols, index=sf_name_idx)
            local_up_col = st.selectbox("SF Local Account Name (ZH)", up_cols, index=sf_local_idx)
            addr_up_col = st.selectbox("SF Account Address", up_cols, index=sf_addr_idx)
            grid_up_col = st.selectbox("SF Account Grid Column", up_cols, index=sf_grid_idx)

        with st.expander("Scoring Configuration", expanded=False):
            name_weight = st.slider("Name Weight (%)", min_value=0, max_value=100, value=60, step=5)
            addr_weight = 100 - name_weight
            st.caption(f"Formula: {name_weight}% (Best of Name Checks) + {addr_weight}% (Address)")

        if st.button("Run Similarity Matching", type="primary"):
            with st.spinner("Finding best Salesforce match for newly discovered restaurants..."):
                matched_records = []
                scraped_rows = scraped_source_df.to_dict("records")
                sf_rows = st.session_state.uploaded_df.to_dict("records")

                w_name = name_weight / 100.0
                w_addr = addr_weight / 100.0

                prepared_sf = []
                for sf_row in sf_rows:
                    raw_sf_name = clean_str(sf_row.get(name_up_col, ""))
                    raw_sf_local = clean_str(sf_row.get(local_up_col, ""))
                    raw_sf_addr = clean_str(sf_row.get(addr_up_col, ""))
                    raw_sf_grid = clean_str(sf_row.get(grid_up_col, ""))

                    clean_sf_zh = extract_chinese(raw_sf_local)
                    clean_sf_name = remove_bracketed_text(raw_sf_name).lower()
                    clean_sf_addr = remove_bracketed_text(raw_sf_addr).lower()

                    prepared_sf.append({
                        "raw_name": raw_sf_name,
                        "raw_local": raw_sf_local,
                        "raw_addr": raw_sf_addr,
                        "raw_grid": raw_sf_grid,
                        "match_name": clean_sf_name,
                        "clean_zh": clean_sf_zh,
                        "match_addr": clean_sf_addr,
                    })

                for sc_row in scraped_rows:
                    raw_sc_poi = clean_str(sc_row.get("poi_id", ""))
                    raw_sc_name_en = clean_str(sc_row.get(name_sc_col, ""))
                    raw_sc_name_zh = clean_str(sc_row.get(local_sc_col, ""))
                    raw_sc_addr_en = clean_str(sc_row.get(addr_en_sc_col, ""))
                    raw_sc_addr_zh = clean_str(sc_row.get(addr_zh_sc_col, ""))

                    match_sc_name = remove_bracketed_text(raw_sc_name_en).lower()
                    match_sc_addr = remove_bracketed_text(raw_sc_addr_en).lower()

                    clean_sc_local = remove_bracketed_text(raw_sc_name_zh).lower()
                    sc_local_zh = extract_chinese(raw_sc_name_zh)
                    sc_name_zh = extract_chinese(raw_sc_name_en)

                    best_match = None
                    best_combined_score = -1.0

                    for sf_item in prepared_sf:
                        # Check 1: Scraped Name vs SF Account Name
                        score_1 = fuzz.token_sort_ratio(match_sc_name, sf_item["match_name"])

                        # Check 2: Scraped Chinese Name vs SF Local Account Name (Chinese part only)
                        score_2 = 0.0
                        if sf_item["clean_zh"] and clean_sc_local:
                            score_2 = max(
                                fuzz.token_sort_ratio(clean_sc_local, sf_item["clean_zh"]),
                                fuzz.token_set_ratio(clean_sc_local, sf_item["clean_zh"]),
                            )
                            if sc_local_zh:
                                score_2 = max(score_2, fuzz.token_sort_ratio(sc_local_zh, sf_item["clean_zh"]))

                        # Check 3: Scraped Name vs SF Local Account Name's Chinese part only
                        score_3 = 0.0
                        if sf_item["clean_zh"]:
                            score_3 = max(
                                fuzz.token_sort_ratio(match_sc_name, sf_item["clean_zh"]),
                                fuzz.token_set_ratio(match_sc_name, sf_item["clean_zh"]),
                            )
                            if sc_name_zh:
                                score_3 = max(score_3, fuzz.token_sort_ratio(sc_name_zh, sf_item["clean_zh"]))

                        # Check 4: Scraped Chinese Name (if not null) vs SF Account Name
                        score_4 = 0.0
                        if clean_sc_local:
                            score_4 = max(
                                fuzz.token_sort_ratio(clean_sc_local, sf_item["match_name"]),
                                fuzz.token_set_ratio(clean_sc_local, sf_item["match_name"]),
                            )
                            if sc_local_zh:
                                score_4 = max(score_4, fuzz.token_sort_ratio(sc_local_zh, sf_item["match_name"]))

                        effective_name_sim = max(score_1, score_2, score_3, score_4)

                        # Address similarity
                        addr_sim = fuzz.token_set_ratio(match_sc_addr, sf_item["match_addr"])

                        combined_score = round((w_name * effective_name_sim) + (w_addr * addr_sim), 2)

                        if combined_score > best_combined_score:
                            best_combined_score = combined_score
                            best_match = {
                                "Scraped_POI_ID": raw_sc_poi,
                                "Scraped_Eng_Name": raw_sc_name_en,
                                "Scraped_Chinese_Name": raw_sc_name_zh,
                                "Scraped_Eng_Address": raw_sc_addr_en,
                                "Scraped_Chinese_Address": raw_sc_addr_zh,
                                "SF_Grid": sf_item["raw_grid"],
                                "SF_Account_Name": sf_item["raw_name"],
                                "SF_Local_Account_Name": sf_item["raw_local"],
                                "SF_Address": sf_item["raw_addr"],
                                "Similarity_%": combined_score,
                                "is_true": "",
                                "Duplicate id": "",
                                "Remarks": "",
                                "_Similarity_Score": combined_score,
                            }

                    if best_match:
                        matched_records.append(best_match)

                st.session_state.matched_master_df = pd.DataFrame(matched_records)
                st.success(f"Successfully matched {len(matched_records):,} new restaurants against SF accounts.")
else:
    st.info("Complete Step 1 (Load OpenRice Data) and Step 3 (Upload SF Accounts) to unlock similarity matching.")


# -----------------------------------------------------------------------------
# STEP 5: View & Export Results (Sorted Descending with Similarity %)
# -----------------------------------------------------------------------------
if st.session_state.matched_master_df is not None:
    st.divider()
    st.subheader("Step 5: View & Export Results")

    OUTPUT_COLUMNS = [
        "Scraped_POI_ID",           # Col A (1)
        "Scraped_Eng_Name",         # Col B (2)
        "Scraped_Chinese_Name",     # Col C (3)
        "Scraped_Eng_Address",      # Col D (4)
        "Scraped_Chinese_Address",  # Col E (5)
        "SF_Grid",                  # Col F (6)
        "SF_Account_Name",          # Col G (7)
        "SF_Local_Account_Name",    # Col H (8)
        "SF_Address",               # Col I (9)
        "Similarity_%",             # Col J (10)
        "is_true",                  # Col K (11)
        "Duplicate id",             # Col L (12)
        "Remarks",                  # Col M (13)
    ]

    master_raw = st.session_state.matched_master_df.sort_values(
        by="Similarity_%", ascending=False
    ).reset_index(drop=True)

    master_df = master_raw[OUTPUT_COLUMNS].copy()
    high_sim_df = master_raw[master_raw["Similarity_%"] >= 90.0][OUTPUT_COLUMNS].copy()
    low_sim_df = master_raw[master_raw["Similarity_%"] < 90.0][OUTPUT_COLUMNS].copy()

    tab1, tab2, tab3 = st.tabs([
        f"Master Records ({len(master_df)})",
        f"Similarity >= 90% ({len(high_sim_df)})",
        f"Similarity < 90% ({len(low_sim_df)})",
    ])

    with tab1:
        st.dataframe(master_df, use_container_width=True)
    with tab2:
        st.dataframe(high_sim_df, use_container_width=True)
    with tab3:
        st.dataframe(low_sim_df, use_container_width=True)

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        master_df.to_excel(writer, sheet_name="Master", index=False)
        high_sim_df.to_excel(writer, sheet_name="Similarity_GTE_90", index=False)
        low_sim_df.to_excel(writer, sheet_name="Similarity_LT_90", index=False)

        workbook = writer.book

        # 1. Apply Dynamic Linking Formulas to the Master Sheet (Columns K, L, M)
        master_ws = workbook["Master"]
        max_master_row = max(master_ws.max_row, 2)
        for r in range(2, max_master_row + 1):
            master_ws[f"K{r}"] = (
                f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},\'Similarity_GTE_90\'!$A:$M,11,FALSE)&"",'
                f'IFERROR(VLOOKUP(A{r},\'Similarity_LT_90\'!$A:$M,11,FALSE)&"","")))'
            )
            master_ws[f"L{r}"] = (
                f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},\'Similarity_GTE_90\'!$A:$M,12,FALSE)&"",'
                f'IFERROR(VLOOKUP(A{r},\'Similarity_LT_90\'!$A:$M,12,FALSE)&"","")))'
            )
            master_ws[f"M{r}"] = (
                f'=IF(A{r}="","",IFERROR(VLOOKUP(A{r},\'Similarity_GTE_90\'!$A:$M,13,FALSE)&"",'
                f'IFERROR(VLOOKUP(A{r},\'Similarity_LT_90\'!$A:$M,13,FALSE)&"","")))'
            )

        # 2. Apply Interactive Dropdowns to Review Tabs (Similarity_GTE_90 & Similarity_LT_90)
        for sheet_name in ["Similarity_GTE_90", "Similarity_LT_90"]:
            ws = workbook[sheet_name]
            max_row = max(ws.max_row, 2) + 500

            dv_is_true = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=True)
            dv_is_true.errorTitle = "Invalid Selection"
            dv_is_true.error = "Please select either TRUE or FALSE."
            ws.add_data_validation(dv_is_true)
            dv_is_true.add(f"K2:K{max_row}")

            remarks_options = "closed_down,not_found_in_sf,shop,invalid,moved,renamed,wrong_closed"
            dv_remarks = DataValidation(type="list", formula1=f'"{remarks_options}"', allow_blank=True)
            dv_remarks.errorTitle = "Invalid Selection"
            dv_remarks.error = "Please choose a valid remark from the picklist."
            ws.add_data_validation(dv_remarks)
            dv_remarks.add(f"M2:M{max_row}")

    excel_buffer.seek(0)

    st.download_button(
        label="Download Multi-Tab Excel Workbook (.xlsx)",
        data=excel_buffer,
        file_name=f"openrice_matched_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

st.divider()


# -----------------------------------------------------------------------------
# STEP 6: Upload Back the Checked Excel
# -----------------------------------------------------------------------------
st.subheader("Step 6: Upload Back Checked Excel")
checked_file = st.file_uploader("Upload your reviewed Excel workbook (.xlsx)", type=["xlsx"])

if st.button("Process Checked Excel", type="primary"):
    if checked_file is not None:
        try:
            xl = pd.ExcelFile(checked_file)
            target_sheet = "Master" if "Master" in xl.sheet_names else xl.sheet_names[0]
            checked_master = pd.read_excel(xl, sheet_name=target_sheet, dtype=str).fillna("")

            poi_col = next(
                (c for c in checked_master.columns if c.lower().strip() in ["scraped_poi_id", "poi_id"]),
                checked_master.columns[0],
            )
            fields_to_backfill = ["is_true", "Duplicate id", "Remarks"]

            sub_lookups = {f: {} for f in fields_to_backfill}
            for sname in ["Similarity_GTE_90", "Similarity_LT_90"]:
                if sname in xl.sheet_names:
                    sub_df = pd.read_excel(xl, sheet_name=sname, dtype=str).fillna("")
                    sub_poi = next((c for c in sub_df.columns if c.lower().strip() in ["scraped_poi_id", "poi_id"]), None)
                    if sub_poi:
                        for _, r in sub_df.iterrows():
                            pid = str(r[sub_poi]).strip()
                            for f in fields_to_backfill:
                                matched_col = next((c for c in sub_df.columns if c.lower().strip() == f.lower()), None)
                                if matched_col:
                                    val = str(r[matched_col]).strip()
                                    if val and val.lower() != "nan" and not val.startswith("="):
                                        sub_lookups[f][pid] = val

            for idx, r in checked_master.iterrows():
                pid = str(r[poi_col]).strip()
                for f in fields_to_backfill:
                    matched_col = next((c for c in checked_master.columns if c.lower().strip() == f.lower()), None)
                    if matched_col:
                        cur_val = str(r.get(matched_col, "")).strip()
                        if cur_val.startswith("="):
                            checked_master.at[idx, matched_col] = sub_lookups[f].get(pid, "")
                        elif (not cur_val or cur_val.lower() == "nan") and pid in sub_lookups[f]:
                            checked_master.at[idx, matched_col] = sub_lookups[f][pid]

            st.session_state.checked_master_df = checked_master
            st.success(f"Successfully loaded '{target_sheet}' tab with {len(checked_master):,} records.")
        except Exception as e:
            st.error(f"Error processing uploaded Excel workbook: {e}")
    else:
        st.warning("Please upload a reviewed .xlsx file first.")

if st.session_state.checked_master_df is not None:
    with st.expander(f"Preview Checked Master Data ({len(st.session_state.checked_master_df):,} rows)"):
        st.dataframe(st.session_state.checked_master_df.head(10), use_container_width=True)

st.divider()


# -----------------------------------------------------------------------------
# STEP 7: Export Final Data Files (Enriched via Google Drive & Google Sheets)
# -----------------------------------------------------------------------------
st.subheader("Step 7: Export Processed Reports")

if st.session_state.checked_master_df is not None:
    master_df = st.session_state.checked_master_df.copy()

    rem_col = next((c for c in master_df.columns if c.lower().strip() == "remarks"), None)
    poi_col = next((c for c in master_df.columns if c.lower().strip() in ["scraped_poi_id", "poi_id"]), None)
    grid_col = next((c for c in master_df.columns if c.lower().strip() in ["sf_grid", "grid"]), None)
    is_true_col = next((c for c in master_df.columns if c.lower().strip() == "is_true"), None)
    dup_id_col = next((c for c in master_df.columns if c.lower().strip() in ["duplicate id", "duplicate_id"]), None)

    if not rem_col or not poi_col:
        st.error("Required columns ('Remarks' or 'Scraped_POI_ID') not found in Master data.")
    else:
        norm_rem_series = master_df[rem_col].astype(str).str.strip().str.lower().str.replace(" ", "_")
        mask_not_found = norm_rem_series == "not_found_in_sf"

        # -------------------------------------------------------------------------
        # EXPORT 1: Salesforce Leads CSV (Remarks == "not_found_in_sf")
        # -------------------------------------------------------------------------
        st.markdown("### 1. Salesforce Leads Import CSV (`Remarks == not_found_in_sf`)")
        filtered_leads_master = master_df[mask_not_found].copy()
        st.write(f"Found **{len(filtered_leads_master):,}** records marked as `not_found_in_sf`.")

        if len(filtered_leads_master) > 0:
            with st.spinner("Loading reference tables and past scrape snapshots from Google Drive..."):
                polygons_data = load_area_polygons(AREA_POLYGON_GSHEET_URL)
                cuisine_dict = load_cuisine_dictionary(CUISINE_DICT_GSHEET_URL)
                poi_index = build_scraped_poi_index()

            lead_rows = []
            for _, m_row in filtered_leads_master.iterrows():
                poi_id = clean_str(m_row.get(poi_col, ""))
                scraped_source = poi_index.get(poi_id, {})

                # 1. Company Name: Scraped English Name + " " + Scraped Chinese Name
                eng_name = clean_str(m_row.get("Scraped_Eng_Name", scraped_source.get("name", "")))
                chi_name = clean_str(m_row.get("Scraped_Chinese_Name", scraped_source.get("local_name", "")))
                if eng_name and chi_name:
                    company = f"{eng_name} {chi_name}"
                else:
                    company = eng_name or chi_name

                # 2. Website URL
                url_keys = ["url", "website", "link", "openrice_url", "detail_url"]
                website = ""
                for k in url_keys:
                    if clean_str(scraped_source.get(k, "")):
                        website = clean_str(scraped_source.get(k, ""))
                        break
                if not website and poi_id:
                    website = f"https://www.openrice.com/en/hongkong/r-p{poi_id}"

                # 3. MobilePhone
                phone_keys = ["phone", "telephone", "tel", "mobile", "contact", "mobilephone", "phone_number"]
                phone = ""
                for k in phone_keys:
                    if clean_str(scraped_source.get(k, "")):
                        phone = clean_str(scraped_source.get(k, ""))
                        break

                # 4. SF_Category from cuisine Google Sheet
                raw_cuisine = clean_str(
                    scraped_source.get("cuisine", scraped_source.get("cuisines", scraped_source.get("cuisine_type", "")))
                )
                first_c = get_first_cuisine(raw_cuisine)
                category = cuisine_dict.get(first_c.lower(), "")
                if not category and first_c:
                    category = cuisine_dict.get(remove_bracketed_text(first_c).lower(), "")

                # 5. Area and District from Polygon Google Sheet lookup
                lat_val = scraped_source.get("latitude", scraped_source.get("lat", ""))
                lng_val = scraped_source.get("longitude", scraped_source.get("lng", scraped_source.get("long", "")))
                district, area = "", ""
                if lat_val and lng_val and polygons_data:
                    district, area = find_district_and_area(lat_val, lng_val, polygons_data)

                # 6. Street and Local address line
                street = clean_str(m_row.get("Scraped_Eng_Address", scraped_source.get("address_en", "")))
                local_addr = clean_str(m_row.get("Scraped_Chinese_Address", scraped_source.get("address_zh", "")))

                # 7. Number of Outlets Per Chain
                branch_keys = ["branches", "branch_count", "number_of_branches", "outlets", "branch"]
                branches = ""
                for k in branch_keys:
                    if clean_str(scraped_source.get(k, "")):
                        branches = clean_str(scraped_source.get(k, ""))
                        break
                if not branches:
                    branches = "1"

                lead_rows.append({
                    "Lead Record Type": "FP Lead",
                    "Company": company,
                    "City": "Hong Kong",
                    "LeadSource": "IMPORT",
                    "FirstName": "x",
                    "LastName": "x",
                    "Status": "New",
                    "Competitor": "Openrice.com",
                    "Website": website,
                    "Target Partner": "Basic Lead",
                    "Price Range": "$$",
                    "Delivery Service": "DH Delivery",
                    "Description": f"{poi_id}#op_scrape_daily",
                    "MobilePhone": phone,
                    "Vertical": "Restaurant",
                    "Vertical Segment": "Regular Restaurant",
                    "Category": category,
                    "Area": area,
                    "District": district,
                    "Street": street,
                    "Local address line": local_addr,
                    "Number of Outlets Per Chain": branches,
                    "Platform": "Foodpanda",
                    "Lead Data Origin": "Openrice",
                })

            lead_df = pd.DataFrame(lead_rows)
            st.dataframe(lead_df, use_container_width=True)

            csv_leads_data = lead_df.to_csv(index=False, encoding="utf-8-sig")
            st.download_button(
                label=f"Download {len(lead_df)} Leads as CSV",
                data=csv_leads_data,
                file_name=f"{datetime.now().strftime('%Y%m%d')}_bulk_insert_lead_op.csv",
                mime="text/csv",
                type="primary",
            )
        else:
            st.info("No records marked as `not_found_in_sf` found.")

        st.markdown("---")

        # -------------------------------------------------------------------------
        # EXPORT 2: Reconciliation CSV (Remarks != "not_found_in_sf")
        # -------------------------------------------------------------------------
        st.markdown("### 2. Reconciliation & Account Update CSV (`Remarks != not_found_in_sf`)")
        st.caption("Exports `poi`, `grid` (mapped grid if is_true=TRUE; Duplicate id if is_true=FALSE), and `Remarks`.")

        include_unreviewed = st.checkbox(
            "Include unreviewed rows (rows with blank is_true and blank Remarks)",
            value=False,
            help="When unchecked, only records that have been reviewed (is_true, Duplicate id, or Remarks filled) are exported.",
        )

        reconciliation_rows = []
        for _, m_row in master_df.iterrows():
            rem_val = clean_str(m_row.get(rem_col, ""))
            norm_rem = rem_val.lower().replace(" ", "_")

            if norm_rem == "not_found_in_sf":
                continue

            poi_val = clean_str(m_row.get(poi_col, ""))
            grid_mapped = clean_str(m_row.get(grid_col, ""))
            is_true_val = clean_str(m_row.get(is_true_col, "")).upper()
            dup_id_val = clean_str(m_row.get(dup_id_col, ""))

            if not include_unreviewed:
                if not is_true_val and not rem_val and not dup_id_val:
                    continue

            if is_true_val == "TRUE":
                target_grid = grid_mapped
            elif is_true_val == "FALSE":
                target_grid = dup_id_val
            else:
                target_grid = dup_id_val if dup_id_val else grid_mapped

            reconciliation_rows.append({
                "poi": poi_val,
                "grid": target_grid,
                "Remarks": rem_val,
            })

        recon_df = pd.DataFrame(reconciliation_rows)
        st.write(f"Found **{len(recon_df):,}** records matching this condition.")

        if len(recon_df) > 0:
            st.dataframe(recon_df, use_container_width=True)

            csv_recon_data = recon_df.to_csv(index=False, encoding="utf-8-sig")
            st.download_button(
                label=f"Download {len(recon_df)} Reconciliation Records as CSV",
                data=csv_recon_data,
                file_name=f"{datetime.now().strftime('%Y%m%d')}_Existing_openrice_accounts.csv",
                mime="text/csv",
                type="primary",
            )
        else:
            st.info("No records matching the reconciliation condition.")
else:
    st.info("Upload and process the reviewed Excel file in Step 6 to enable Step 7 exports.")


# -----------------------------------------------------------------------------
# STEP 8: Quick Copy Tag
# -----------------------------------------------------------------------------
st.divider()
st.subheader("Step 8: Copy Tag")

copy_tag_text = "#scrapping_op"

copy_button_html = f"""
<div style="display: flex; align-items: center; gap: 12px; font-family: sans-serif;">
    <button id="copyBtn" onclick="copyTag()" style="
        background-color: #FF4B4B;
        color: white;
        border: none;
        padding: 9px 18px;
        border-radius: 6px;
        font-size: 14px;
        font-weight: 600;
        cursor: pointer;
        transition: 0.2s;
    ">Copy "{copy_tag_text}"</button>
    <span id="copiedNotice" style="color: #0f9d58; font-weight: 600; display: none; font-size: 14px;">Copied to clipboard!</span>
</div>
<script>
function copyTag() {{
    const textToCopy = "{copy_tag_text}";
    if (navigator.clipboard && window.isSecureContext) {{
        navigator.clipboard.writeText(textToCopy).then(() => {{
            showNotice();
        }}).catch(err => {{
            fallbackCopy(textToCopy);
        }});
    }} else {{
        fallbackCopy(textToCopy);
    }}
}}

function fallbackCopy(text) {{
    const textarea = document.createElement("textarea");
    textarea.value = text;
    textarea.style.position = "fixed";
    textarea.style.opacity = "0";
    document.body.appendChild(textarea);
    textarea.focus();
    textarea.select();
    try {{
        document.execCommand("copy");
        showNotice();
    }} catch (e) {{
        alert("Unable to auto-copy. Please copy manually: " + text);
    }}
    document.body.removeChild(textarea);
}}

function showNotice() {{
    const notice = document.getElementById("copiedNotice");
    notice.style.display = "inline";
    setTimeout(() => {{
        notice.style.display = "none";
    }}, 2000);
}}
</script>
"""

col_action, col_preview = st.columns([1, 2])
with col_action:
    components.html(copy_button_html, height=50)
with col_preview:
    st.code(copy_tag_text, language="text")
