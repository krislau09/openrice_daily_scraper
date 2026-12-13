import json
import os
from pathlib import Path
import gspread
import pandas as pd
from google.oauth2.service_account import Credentials

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


def _load_credentials_and_sheet_id() -> tuple[Credentials, str]:
    # 1. Try Streamlit secrets first (when running inside Streamlit)
    try:
        import streamlit as st
        if "gcp_service_account" in st.secrets:
            creds_dict = dict(st.secrets["gcp_service_account"])
            sheet_id = st.secrets.get("SPREADSHEET_ID") or creds_dict.get("SPREADSHEET_ID")
            if not sheet_id:
                raise RuntimeError("SPREADSHEET_ID is missing from Streamlit Secrets.")
            creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
            return creds, sheet_id
    except RuntimeError:
        raise
    except Exception:
        pass

    # 2. Fallback: read local .streamlit/secrets.toml (when running scraper standalone/CLI)
    secrets_path = Path(__file__).parent / ".streamlit" / "secrets.toml"
    if secrets_path.exists():
        try:
            import tomllib  # Python 3.11+
        except ImportError:
            import tomli as tomllib
        with secrets_path.open("rb") as f:
            data = tomllib.load(f)
        if "gcp_service_account" not in data:
            raise RuntimeError(
                f"Found secrets.toml, but missing [gcp_service_account]. Keys found: {list(data.keys())}"
            )
        creds_dict = data["gcp_service_account"]
        sheet_id = data.get("SPREADSHEET_ID") or creds_dict.get("SPREADSHEET_ID")
        if not sheet_id:
            raise RuntimeError("SPREADSHEET_ID is missing from secrets.toml.")
        creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
        return creds, sheet_id

    # 3. Fallback: environment variables
    creds_json = os.environ.get("GCP_SERVICE_ACCOUNT_JSON")
    sheet_id = os.environ.get("SPREADSHEET_ID")
    if creds_json and sheet_id:
        creds = Credentials.from_service_account_info(json.loads(creds_json), scopes=SCOPES)
        return creds, sheet_id

    raise RuntimeError(
        "Missing [gcp_service_account] in Streamlit Cloud Secrets. "
        "Go to App Settings -> Secrets and paste your TOML configuration."
    )


def get_spreadsheet() -> gspread.Spreadsheet:
    creds, sheet_id = _load_credentials_and_sheet_id()
    client = gspread.authorize(creds)
    return client.open_by_key(sheet_id)


def read_sheet_df(tab_name: str) -> pd.DataFrame:
    """Reads a worksheet tab into a DataFrame. Creates the tab if it doesn't exist."""
    sh = get_spreadsheet()
    try:
        ws = sh.worksheet(tab_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=tab_name, rows=1000, cols=20)
        return pd.DataFrame()

    records = ws.get_all_records(value_render_option="FORMATTED_VALUE")
    if not records:
        return pd.DataFrame()
    return pd.DataFrame(records).fillna("").astype(str)


def write_sheet_df(tab_name: str, df: pd.DataFrame) -> None:
    """Overwrites a worksheet tab with a DataFrame."""
    sh = get_spreadsheet()
    try:
        ws = sh.worksheet(tab_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=tab_name, rows=max(len(df) + 10, 100), cols=max(len(df.columns) + 2, 20))

    ws.clear()
    if df.empty:
        return

    clean_df = df.fillna("").astype(str)
    rows = [clean_df.columns.tolist()] + clean_df.values.tolist()
    ws.update(rows, value_input_option="RAW")
