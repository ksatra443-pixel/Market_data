import nest_asyncio
import asyncio
from telethon import TelegramClient
from telethon.tl.functions.messages import GetHistoryRequest
import pandas as pd
import re
from datetime import datetime, timedelta
import streamlit as st
import plotly.express as px
import pytz
from rapidfuzz import fuzz, process
import time
import folium
from sklearn.cluster import DBSCAN
import numpy as np
import random
import sqlite3
from folium.plugins import HeatMap
import os
import base64
import hashlib
from io import BytesIO
from google.oauth2.service_account import Credentials
import gspread
from streamlit.errors import StreamlitSecretNotFoundError
from telegram_reporting import (
    PDFReportError,
    TelegramConfigurationError,
    TelegramDeliveryError,
    build_report_filename,
    build_telegram_message,
    get_telegram_api_credentials,
    generate_branch_pdf,
    get_telegram_chat_id,
    send_telegram_report,
    TELEGRAM_BRANCH_GROUPS,
)

# from oauth2client.service_account import ServiceAccountCredentials
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SHEET_ID = os.environ.get("GOOGLE_SHEET_ID", "")
if not SHEET_ID:
    try:
        SHEET_ID = st.secrets.get("GOOGLE_SHEET_ID", "")
    except StreamlitSecretNotFoundError:
        pass
if not SHEET_ID:
    raise RuntimeError("Configure GOOGLE_SHEET_ID in Streamlit secrets or the environment.")
WORKSHEET_NAME = "retail_data"
SENDER_NAME_MAPPING_FILE = os.path.join(BASE_DIR, "RM_standard_name.xlsx")

# === MUST BE THE FIRST STREAMLIT COMMAND ===
st.set_page_config(
    page_title="Sales Performance Dashboard", layout="wide", page_icon="📊"
)

nest_asyncio.apply()

try:
    telegram_secrets = st.secrets
except StreamlitSecretNotFoundError:
    telegram_secrets = {}
api_id, api_hash = get_telegram_api_credentials(telegram_secrets)
session_name = "customer_session_2"

# === Custom CSS ===
st.markdown(
    """
    <style>
        .main-header {
            background: linear-gradient(135deg, #14532D 0%, #16A34A 50%, #4ADE80 100%);
            padding: 25px;
            border-radius: 15px;
            color: white;
            text-align: center;
            margin-bottom: 25px;
            box-shadow: 0 6px 18px rgba(0, 0, 0, 0.10);
        }

        .function-card {
            background: white;
            padding: 25px;
            border-radius: 15px;
            box-shadow: 0 6px 18px rgba(0, 0, 0, 0.08);
            margin-bottom: 25px;
            border-left: 6px solid #16A34A;
        }

        .stButton > button {
            background: linear-gradient(135deg, #166534 0%, #16A34A 100%);
            color: white;
            border: none;
            padding: 12px 24px;
            border-radius: 10px;
            font-weight: 600;
            transition: all 0.3s ease;
        }

        .stButton > button:hover {
            transform: translateY(-2px);
            box-shadow: 0 6px 14px rgba(0, 0, 0, 0.18);
        }

        .block-container {
            padding-top: 1.2rem;
        }

        .kpi-shell {
            background: linear-gradient(135deg, #ecfdf3 0%, #f7fff9 55%, #ffffff 100%);
            border: 1px solid #bbf7d0;
            border-radius: 16px;
            padding: 16px 18px;
            margin: 14px 0 16px 0;
            box-shadow: 0 10px 24px rgba(22, 101, 52, 0.08);
        }

        .kpi-shell h4 {
            margin: 0;
            color: #14532d;
            font-size: 1.1rem;
            font-weight: 800;
        }

        .kpi-shell p {
            margin: 6px 0 0 0;
            color: #4b5563;
            font-size: 0.93rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


def get_base64_encoded_image(image_path):
    with open(image_path, "rb") as img_file:
        return base64.b64encode(img_file.read()).decode("utf-8")


def format_amount(value):
    if pd.isna(value) or str(value).strip() == "":
        return ""
    val_str = str(value).strip()
    if val_str.lower().endswith("k"):
        return val_str
    try:
        num = float(val_str.replace("$", "").replace(",", ""))
        return f"${num:,.2f}"
    except Exception:
        return val_str


def make_csv_download(df):
    """Create a CSV export that preserves Khmer text correctly on Windows/Excel."""
    return df.to_csv(index=False, encoding="utf-8-sig")


def make_excel_download(df):
    """Create an Excel export for download."""
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Customers")
    buffer.seek(0)
    return buffer.getvalue()


def format_interest(value):
    if pd.isna(value) or str(value).strip() in ["", "nan", "None", "null"]:
        return ""

    val_str = str(value).strip()
    clean_val = val_str.replace("%", "").strip()

    conversion_attempts = [
        lambda x: float(x),
        lambda x: float(x.replace(",", "").replace(" ", "")),
        lambda x: (
            float(re.search(r"[-+]?\d*\.?\d+", x).group())
            if re.search(r"[-+]?\d*\.?\d+", x)
            else None
        ),
    ]

    for convert_func in conversion_attempts:
        try:
            num = convert_func(clean_val)
            if num is not None:
                return f"{num:.1f}%"
        except (ValueError, AttributeError):
            continue

    return ""


def shorten_branch_name(branch_name):
    """
    Examples:
    - Sales Photo Report NRM -> NRM
    - Sales Photo Report 271M -> 271M
    - Sales Photo Report 598M -> 598M
    - DIB Market Improvement -> DIB
    """
    if pd.isna(branch_name):
        return "Unknown"

    name = str(branch_name).strip()

    if name.casefold().endswith("dib market improvement"):
        return "DIB"

    if name.endswith("BB_II"):
        return "BB_II"

    if len(name) >= 4 and name[-4:] in ["271M", "598M"]:
        return name[-4:]

    if len(name) >= 3:
        return name[-3:].strip()

    return name


def is_filled_value(value):
    if value is None:
        return False

    # Some Sheet cells can arrive as non-scalar values. Avoid using an array-like
    # result from pd.isna() directly in an if statement, which raises ValueError.
    try:
        missing = pd.isna(value)
        if isinstance(missing, (bool, np.bool_)) and missing:
            return False
        if isinstance(missing, (list, tuple, np.ndarray, pd.Series)) and np.all(
            missing
        ):
            return False
    except (TypeError, ValueError):
        pass

    value_str = str(value).strip()
    invalid_tokens = {
        "",
        "nan",
        "none",
        "null",
        "nat",
        "<na>",
        "n/a",
        "na",
        "n.a",
        "n\\a",
        "not available",
        "nil",
        "-",
        "--",
        "__",
    }
    return value_str.lower() not in invalid_tokens


def normalize_tel_for_count(value):
    """Normalize telephone values so formatting differences count together."""
    if not is_filled_value(value):
        return ""

    tel = str(value).strip().lower()
    digits = re.sub(r"\D", "", tel)
    return digits


def format_tel_value(value):
    """Add a leading zero only to telephone-like values, never labels such as OTG."""
    text = str(value).strip()
    digits = re.sub(r"\D", "", text)
    if not digits or text.lower() == "nan":
        return text
    return f"0{text}" if not digits.startswith("0") else text


def normalize_sender_id(value):
    """Normalize sender ID values to digits only and remove common country prefixes."""
    if not is_filled_value(value):
        return ""

    sender_id = str(value).strip().lower()
    # Spreadsheet tools can expose integer IDs as strings ending in `.0`.
    sender_id = re.sub(r"\.0+$", "", sender_id)
    digits = re.sub(r"\D", "", sender_id)
    if digits.startswith("855"):
        digits = digits[3:]
    if digits.startswith("0") and len(digits) > 1:
        digits = digits[1:]
    return digits


def find_sender_column(df, possible_names):
    lower_names = {col.strip().lower(): col for col in df.columns}
    for name in possible_names:
        if name.lower() in lower_names:
            return lower_names[name.lower()]
    return None


def categorize_status_category(status_value):
    status = str(status_value).strip().lower()
    if "not interested" in status or status == "ni":
        return "NI"
    if "appointment" in status or ("interested" in status and "appointment" in status) or status == "ap":
        return "AP"
    if "open for more information" in status or ("open" in status and any(token in status for token in ["information", "info", "more"])) or status == "op":
        return "OP"
    if "study initiated" in status or "study" in status or status == "st":
        return "ST"
    return "Others"


def build_branch_sales_kpi(df):
    required_info_fields = [
        "Name",
        "Tel",
        "Bank",
        "Business",
        "Amount",
        "Interest",
        "Loan_Type",
        "Tenure",
        "Maturity",
    ]

    if df.empty or "Source_Channel" not in df.columns:
        return pd.DataFrame(
            columns=["Branch", "KPI_Score", "Fill_Rate", "Total_Customers"]
        )

    score_df = df.copy()

    for field in required_info_fields:
        if field not in score_df.columns:
            score_df[field] = ""

    score_df["Branch"] = (
        score_df["Source_Channel"]
        .fillna("Unknown")
        .astype(str)
        .str.strip()
        .replace("", "Unknown")
        .apply(shorten_branch_name)
    )

    filled_matrix = score_df[required_info_fields].apply(
        lambda col: col.map(is_filled_value)
    )
    score_df["Row_Quality_Score"] = (
        filled_matrix.sum(axis=1) / len(required_info_fields) * 100
    )

    branch_kpi = (
        score_df.groupby("Branch", as_index=False)
        .agg(
            Total_Customers=("Branch", "size"),
            Fill_Rate=("Row_Quality_Score", "mean"),
        )
        .sort_values(["Fill_Rate", "Total_Customers"], ascending=[False, False])
    )

    # Floor score so it never rounds up; less information always stays lower.
    branch_kpi["KPI_Score"] = (
        np.floor(branch_kpi["Fill_Rate"]).clip(lower=1, upper=100).astype(int)
    )
    branch_kpi["Fill_Rate"] = branch_kpi["Fill_Rate"].round(1)
    return branch_kpi


@st.cache_resource
def connect_to_google_sheets():
    try:
        scope = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive.file",
        ]

        if "service_account" not in st.secrets:
            st.error("❌ Google Sheets credentials not found in secrets")
            st.info("Please add your service account credentials to Streamlit secrets")
            return None

        creds_dict = dict(st.secrets["service_account"])

        required_fields = ["type", "project_id", "private_key", "client_email"]
        for field in required_fields:
            if field not in creds_dict:
                st.error(f"❌ Missing required field in secrets: {field}")
                return None

        credentials = Credentials.from_service_account_info(
            creds_dict,
            scopes=scope,
        )

        gc = gspread.authorize(credentials)
        return gc

    except Exception as e:
        st.session_state["google_sheets_error"] = str(e)
        st.error(f"❌ Failed to connect to Google Sheets: {str(e)}")
        try:
            st.info(
                "💡 Make sure your Google Sheet is shared with: "
                + st.secrets["service_account"]["client_email"]
            )
        except Exception:
            pass
        return None


def load_sheet_data(_gc, sheet_id, worksheet_name):
    try:
        if _gc is None:
            st.error("❌ Google Sheets client is not initialized")
            return pd.DataFrame()

        if not sheet_id:
            st.error("❌ Sheet ID is required")
            return pd.DataFrame()

        if not worksheet_name:
            st.error("❌ Worksheet name is required")
            return pd.DataFrame()

        try:
            spreadsheet = _gc.open_by_key(sheet_id)
        except gspread.SpreadsheetNotFound:
            st.error(f"❌ Spreadsheet not found with ID: {sheet_id}")
            return pd.DataFrame()
        except Exception as e:
            error_message = str(e)
            st.session_state["google_sheets_error"] = error_message
            if "Invalid JWT Signature" in error_message:
                st.error(
                    "❌ Google rejected the service-account signature. The configured "
                    "private key is no longer active for this service account."
                )
                st.info(
                    "💡 The spreadsheet and worksheet settings are unchanged. An active "
                    "private key for the same service account must be supplied by the "
                    "Google Cloud project administrator."
                )
            else:
                st.error(f"❌ Failed to open spreadsheet: {error_message}")
            return pd.DataFrame()

        try:
            sheet = spreadsheet.worksheet(worksheet_name)
        except gspread.exceptions.WorksheetNotFound:
            st.error(f"❌ Worksheet '{worksheet_name}' not found in the spreadsheet")
            return pd.DataFrame()

        try:
            data = sheet.get_all_records()
            if not data:
                st.info(f"📭 No data found in worksheet '{worksheet_name}'")
                return pd.DataFrame()
            st.session_state.pop("google_sheets_error", None)
            return pd.DataFrame(data)

        except Exception as e:
            st.error(f"❌ Failed to read data from worksheet: {str(e)}")
            return pd.DataFrame()

    except Exception as e:
        st.error(f"❌ Unexpected error loading from Google Sheets: {str(e)}")
        return pd.DataFrame()


def _load_sender_name_mapping(mapping_file_path, mapping_file_mtime):
    """Load the Sender_ID -> RM_Name mapping from the local Excel file."""
    try:
        if not os.path.exists(mapping_file_path):
            return {}, {}

        mapping_df = pd.read_excel(mapping_file_path, sheet_name=0, dtype=str)
        mapping_df = mapping_df.rename(columns=str.strip)

        sender_id_col = find_sender_column(
            mapping_df,
            ["Sender_ID", "Sender ID", "sender_id", "sender id", "senderid"],
        )
        rm_name_col = find_sender_column(
            mapping_df,
            [
                "RM_Name",
                "RM Name",
                "RMName",
                # Keep compatibility with older versions of the workbook.
                "Standard_Name",
                "Standard Name",
            ],
        )

        if sender_id_col is None or rm_name_col is None:
            return {}, {}

        mapping_df = mapping_df[[sender_id_col, rm_name_col]].rename(
            columns={sender_id_col: "Sender_ID", rm_name_col: "RM_Name"}
        )
        mapping_df = mapping_df.dropna(subset=["Sender_ID", "RM_Name"]).copy()
        mapping_df["Sender_ID"] = mapping_df["Sender_ID"].astype(str).str.strip()
        mapping_df["RM_Name"] = mapping_df["RM_Name"].astype(str).str.strip()
        mapping_df["Sender_ID_Normalized"] = mapping_df["Sender_ID"].apply(normalize_sender_id)
        mapping_df = mapping_df[
            (mapping_df["Sender_ID_Normalized"] != "")
            & mapping_df["RM_Name"].map(is_filled_value)
        ].drop_duplicates(subset=["Sender_ID_Normalized"], keep="last")

        raw_map = mapping_df.set_index("Sender_ID")["RM_Name"].to_dict()
        normalized_map = mapping_df.set_index("Sender_ID_Normalized")["RM_Name"].to_dict()
        return raw_map, normalized_map
    except Exception as e:
        st.warning(f"Unable to load sender name mapping: {e}")
        return {}, {}

@st.cache_data(ttl=3600)
def load_rm_name_mapping(mapping_file_path, mapping_file_mtime):
    return _load_sender_name_mapping(mapping_file_path, mapping_file_mtime)


def add_standard_sender_name(df):
    """Populate RM from the Excel RM_Name matched by Sender_ID."""
    df = df.copy()
    mapping_mtime = None
    if os.path.exists(SENDER_NAME_MAPPING_FILE):
        mapping_mtime = os.path.getmtime(SENDER_NAME_MAPPING_FILE)
    raw_map, normalized_map = load_rm_name_mapping(
        SENDER_NAME_MAPPING_FILE, mapping_mtime
    )

    sender_id_col = find_sender_column(df, ["Sender_ID", "Sender ID", "sender_id", "sender id", "senderid", "sender-id"])
    sender_name_col = find_sender_column(df, ["Sender_Name", "Sender Name", "sender_name", "sender name", "sendername"])

    if sender_id_col is not None:
        df["Sender_ID"] = df[sender_id_col].astype(str).str.strip()
        df["Sender_ID_Normalized"] = df["Sender_ID"].apply(normalize_sender_id)
    if sender_name_col is not None:
        df["Sender_Name"] = df[sender_name_col].astype(str).str.strip()

    # The Excel RM_Name is the canonical frontend name for a matched Sender_ID.
    df["RM"] = ""
    if "Sender_ID" in df.columns:
        df["RM"] = df["Sender_ID"].map(raw_map).astype("object").fillna("")
    if "Sender_ID_Normalized" in df.columns:
        missing_mask = df["RM"].astype(str).str.strip() == ""
        df.loc[missing_mask, "RM"] = (
            df.loc[missing_mask, "Sender_ID_Normalized"]
            .map(normalized_map)
            .astype("object")
            .fillna("")
        )

    # If Sender_ID is not mapped, use the raw Sender_Name value from the sheet
    if "Sender_Name" in df.columns:
        missing_mask = df["RM"].astype(str).str.strip() == ""
        df.loc[missing_mask, "RM"] = (
            df.loc[missing_mask, "Sender_Name"].astype("object").fillna("")
        )

    # Remove internal helper column before display
    if "Sender_ID_Normalized" in df.columns:
        df = df.drop(columns=["Sender_ID_Normalized"])

    return df


@st.cache_data
def get_telegram_data():
    gc = connect_to_google_sheets()
    if gc:
        return load_sheet_data(gc, SHEET_ID, WORKSHEET_NAME)
    return pd.DataFrame()


@st.cache_data
def prepare_sales_df(raw_df):
    df = raw_df.copy()

    if "Name" in df.columns:
        df = df[df["Name"].notna() & (df["Name"].astype(str).str.strip() != "")]

    if "Sender_Name" in df.columns:
        df = df[
            (df["Sender_Name"].astype(str).str.strip() != "Zana MAM")
            & (df["Sender_Name"].astype(str).str.strip() != "Khemra BUTH")
        ]

    if "Tel" in df.columns:
        df["Tel"] = df["Tel"].apply(format_tel_value)

    if "Amount" in df.columns:
        df["Amount"] = df["Amount"].apply(format_amount)

    if "Interest" in df.columns:
        df["Interest"] = df["Interest"].apply(format_interest)

    if "Message_Date" in df.columns:
        df["Message_Date"] = pd.to_datetime(df["Message_Date"], errors="coerce")

    return df


def style_sales_dataframe(df):
    styler = df.style.hide(axis="index")

    def highlight_row(row):
        potential = str(row.get("Potential", "")).strip().upper()
        if potential == "H":
            return ["background-color: #FFFBEB"] * len(row)
        elif potential == "M":
            return ["background-color: #F6FBF8"] * len(row)
        return [""] * len(row)

    def color_potential(val):
        val = str(val).strip().upper()
        if val == "H":
            return "background-color: #FEF3C7; color: #92400E; font-weight: 800; text-align: center;"
        elif val == "M":
            return "background-color: #DBEAFE; color: #1E40AF; font-weight: 800; text-align: center;"
        elif val == "L":
            return "background-color: #DCFCE7; color: #166534; font-weight: 800; text-align: center;"
        return "background-color: #F3F4F6; color: #4B5563; font-weight: 700; text-align: center;"

    def color_status(val):
        status = str(val).strip().lower()
        if any(word in status for word in ["approved", "complete", "active", "success"]):
            return "background-color: #DCFCE7; color: #166534; font-weight: 700; text-align: center;"
        if any(word in status for word in ["pending", "follow", "progress", "waiting"]):
            return "background-color: #FEF3C7; color: #92400E; font-weight: 700; text-align: center;"
        if any(word in status for word in ["reject", "cancel", "decline", "inactive"]):
            return "background-color: #FEE2E2; color: #991B1B; font-weight: 700; text-align: center;"
        return "background-color: #F3F4F6; color: #4B5563; font-weight: 600; text-align: center;"

    styler = styler.apply(highlight_row, axis=1)

    if "Potential" in df.columns:
        styler = styler.map(color_potential, subset=["Potential"])

    if "Status" in df.columns:
        styler = styler.map(color_status, subset=["Status"])

    if "Tel" in df.columns:
        styler = styler.map(
            lambda _: "color: #0F3D5E; font-weight: 700; white-space: nowrap;",
            subset=["Tel"],
        )

    if "Amount" in df.columns:
        styler = styler.map(
            lambda _: "color: #166534; font-weight: 800; text-align: right; white-space: nowrap;",
            subset=["Amount"],
        )

    if "Bank" in df.columns:
        styler = styler.map(
            lambda _: "color: #1F2937; font-weight: 700;",
            subset=["Bank"],
        )

    styler = styler.set_properties(
        **{
            "text-align": "left",
            "white-space": "pre-wrap",
            "font-size": "14px",
            "color": "#273444",
            "border-bottom": "1px solid #E5E7EB",
            "padding": "11px 12px",
        }
    )

    if "No." in df.columns:
        styler = styler.set_properties(
            subset=["No."],
            **{
                "background-color": "#ECFDF5",
                "color": "#166534",
                "font-weight": "800",
                "text-align": "center",
                "white-space": "nowrap",
                "border-right": "1px solid #BBF7D0",
            },
        )

    styler = styler.set_table_styles(
        [
            {
                "selector": "table",
                "props": [
                    ("table-layout", "fixed"),
                    ("width", "100%"),
                    ("border-collapse", "separate"),
                    ("border-spacing", "0"),
                    ("font-family", "Inter, Segoe UI, Arial, sans-serif"),
                ],
            },
            {
                "selector": "th",
                "props": [
                    ("background-color", "#0B4F3C"),
                    ("color", "#FFFFFF"),
                    ("font-weight", "700"),
                    ("text-align", "left"),
                    ("font-size", "13px"),
                    ("letter-spacing", "0.35px"),
                    ("border-bottom", "3px solid #C6A15B"),
                    ("padding", "12px"),
                ],
            },
            {
                "selector": "td",
                "props": [
                    ("border-right", "1px solid #EEF1F4"),
                    ("vertical-align", "middle"),
                    ("line-height", "1.35"),
                ],
            },
            {
                "selector": "tbody tr:hover td",
                "props": [("background-color", "#ECFDF5")],
            },
            {
                "selector": "th.col0, td.col0",
                "props": [
                    ("width", "54px"),
                    ("min-width", "54px"),
                    ("max-width", "54px"),
                    ("text-align", "center"),
                ],
            },
        ]
    )
    return styler


def read_telegram_settings():
    try:
        configured_secrets = st.secrets
    except StreamlitSecretNotFoundError:
        configured_secrets = {}

    token = os.environ.get("TELEGRAM_BOT_TOKEN") or configured_secrets.get(
        "TELEGRAM_BOT_TOKEN", ""
    )
    branch_groups = configured_secrets.get(
        "TELEGRAM_BRANCH_GROUPS",
        configured_secrets.get("BRANCH_TELEGRAM_GROUPS"),
    )
    if branch_groups is None:
        branch_groups = TELEGRAM_BRANCH_GROUPS
    return (token.strip() if isinstance(token, str) else ""), branch_groups


def render_telegram_daily_report(
    records,
    selected_branch,
    selected_status,
    date_filter_type,
    start_date,
    end_date,
):
    st.markdown("### Telegram Daily Report")

    branch_code = (
        shorten_branch_name(selected_branch) if selected_branch != "All" else "All"
    )
    if start_date == end_date and date_filter_type != "Date Range":
        reporting_period = start_date.strftime("%d %B %Y")
    else:
        reporting_period = (
            f"{start_date.strftime('%d %B %Y')} – {end_date.strftime('%d %B %Y')}"
        )

    token, branch_groups = read_telegram_settings()
    destination = "Select a specific branch"
    configuration_error = None
    if branch_code != "All":
        try:
            get_telegram_chat_id(branch_code, branch_groups)
            destination = f"Configured Telegram group for {branch_code}"
        except TelegramConfigurationError as exc:
            configuration_error = str(exc)
            destination = "Not configured"

    st.write(f"**Selected branch:** {branch_code}")
    st.write(f"**Selected date range:** {reporting_period}")
    st.write(f"**Total matching records:** {len(records):,}")
    st.write(f"**Telegram delivery destination:** {destination}")
    if configuration_error:
        st.caption(configuration_error)

    if records.empty:
        st.warning("There are no matching records. No Telegram report will be sent.")
        return

    report_hash = pd.util.hash_pandas_object(records, index=False).values.tobytes()
    fingerprint = hashlib.sha256(
        (
            f"{branch_code}|{selected_status}|{date_filter_type}|"
            f"{start_date}|{end_date}|"
        ).encode("utf-8")
        + report_hash
    ).hexdigest()
    sent_reports = st.session_state.setdefault("sent_telegram_report_fingerprints", [])
    already_sent = fingerprint in sent_reports

    if already_sent:
        st.info("This report has already been sent during this session.")

    if st.button(
        "📤 Send Daily Report to Telegram",
        disabled=already_sent,
        key="send_telegram_daily_report",
    ):
        try:
            if branch_code == "All":
                raise TelegramConfigurationError(
                    "Select a specific branch before sending a Telegram report."
                )
            chat_id = get_telegram_chat_id(branch_code, branch_groups)
            if not token:
                raise TelegramConfigurationError(
                    "The Telegram bot token is missing. Configure it in Streamlit secrets "
                    "or the TELEGRAM_BOT_TOKEN environment variable."
                )

            pdf_records = records.copy(deep=True)
            if "Tel" in pdf_records.columns:
                pdf_records["Tel"] = pdf_records["Tel"].map(
                    lambda value: re.sub(
                        r"<span\b[^>]*>.*?</span>",
                        "",
                        str(value),
                        flags=re.IGNORECASE | re.DOTALL,
                    ).strip()
                )

            pdf_content = generate_branch_pdf(
                pdf_records,
                branch_code,
                reporting_period,
            )
            filename = build_report_filename(
                branch_code,
                start_date,
                end_date,
            )
            message = build_telegram_message(
                branch_code,
                reporting_period,
                len(records),
            )
            send_telegram_report(
                token,
                chat_id,
                message,
                pdf_content,
                filename,
            )
        except TelegramConfigurationError as exc:
            st.error(str(exc))
        except PDFReportError as exc:
            st.error(str(exc))
        except TelegramDeliveryError as exc:
            st.error(str(exc))
        else:
            sent_reports.append(fingerprint)
            st.success(f"Daily branch report sent successfully to {branch_code}.")


# =========================
# HEADER
# =========================
header_col1, header_col2, header_col3 = st.columns([1, 3, 1])

with header_col1:
    try:
        logo_path = os.path.join(BASE_DIR, "Logo-CMCB_FA-15.png")
        if os.path.exists(logo_path):
            logo_base64 = get_base64_encoded_image(logo_path)
            st.markdown(
                f"""
                <div style="background: white; padding: 10px; border-radius: 12px;
                            box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
                            display: flex; align-items: center; justify-content: center;">
                    <img src="data:image/png;base64,{logo_base64}"
                         width="100" style="border-radius: 8px;">
                </div>
                """,
                unsafe_allow_html=True,
            )
        else:
            st.markdown(
                """
                <div style="background: #f0f0f0; padding: 20px; border-radius: 12px;
                            text-align: center; color: #666;">
                    <p style="margin: 0;">🏦<br>Logo</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
    except Exception:
        st.markdown(
            """
            <div style="background: #f0f0f0; padding: 20px; border-radius: 12px;
                        text-align: center; color: #666;">
                <p style="margin: 0;">🏦<br>Logo</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

with header_col2:
    st.markdown(
        """
        <div style="text-align: center; padding: 15px;">
            <h1 style="color: #14532D; margin: 0; font-size: 2.2rem; font-weight: 800;">
                Planning, Execution and Customer Data Management
            </h1>
            <p style="color: #16A34A; margin: 5px 0 0 0; font-size: 1.1rem; font-weight: 600;">
                Performance & Execution Management System
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

with header_col3:
    st.markdown("")


def main():
    if st.sidebar.button("🧹 Clear Cache"):
        st.cache_resource.clear()
        st.cache_data.clear()
        st.success("Cache cleared successfully!")

    with st.sidebar:
        st.header("🔧 Debug Info")
        try:
            st.write("Available secrets:", list(st.secrets.keys()))
        except Exception:
            st.write("Secrets not available")

    tab = st.tabs(["📍 Market Visit Presentation"])[0]

    with tab:
        st.markdown(
            """
            <div class="function-card">
                <h2>👥 Customer Portfolio Presentation</h2>
            </div>
            """,
            unsafe_allow_html=True,
        )

        telegram_df = get_telegram_data()

        if not telegram_df.empty:
            required_columns = [
                "RM",
                "Sender_ID",
                "Sender_Name",
                "Name",
                "Tel",
                "Bank",
                "Business",
                "Amount",
                "Interest",
                "Loan_Type",
                "Tenure",
                "Maturity",
                "Potential_Level",
                "Potential_Product",
                "Status",
                "Source_Channel",
                "Message_Date",
                "Remark",
            ]

            available_columns = [
                col for col in required_columns if col in telegram_df.columns
            ]
            display_df = telegram_df[available_columns].copy()
            display_df = add_standard_sender_name(display_df)
            display_df = prepare_sales_df(display_df)

            # Keep the branch overview independent from portfolio-cleaning rules.
            # It should match the raw Google Sheet row totals by branch.
            overview_source_df = telegram_df.copy()
            if "Message_Date" in overview_source_df.columns:
                overview_source_df["Message_Date"] = pd.to_datetime(
                    overview_source_df["Message_Date"], errors="coerce"
                )

            # Count each Tel across the complete dataset before applying any
            # branch, potential, or date filters.
            tel_counts_all_dates = pd.Series(dtype="int64")
            if "Tel" in display_df.columns:
                tel_count_keys = display_df["Tel"].map(normalize_tel_for_count)
                tel_counts_all_dates = tel_count_keys[tel_count_keys != ""].value_counts()

            st.markdown("### 📊 Customer Portfolio Overview")

            today = datetime.now(pytz.timezone("Asia/Phnom_Penh")).date()

            if (
                "Message_Date" in overview_source_df.columns
                and not overview_source_df["Message_Date"].dropna().empty
            ):
                min_date = overview_source_df["Message_Date"].dropna().min().date()
                max_date = overview_source_df["Message_Date"].dropna().max().date()
            else:
                min_date = today
                max_date = today

            # =========================
            # BIG PICTURE CHART FIRST
            # =========================
            overview_df = overview_source_df.copy()

            default_overview_date = today if today <= max_date else max_date

            if "Message_Date" in overview_df.columns:
                overview_df = overview_df[
                    overview_df["Message_Date"].dt.date == default_overview_date
                ]

            if "Source_Channel" in overview_df.columns and not overview_df.empty:
                branch_summary_raw = overview_df.copy()
                branch_summary_raw["Branch"] = (
                    branch_summary_raw["Source_Channel"]
                    .fillna("Unknown")
                    .astype(str)
                    .str.strip()
                    .apply(shorten_branch_name)
                )

                branch_summary = (
                    branch_summary_raw.groupby("Branch", as_index=False)
                    .size()
                    .rename(columns={"size": "Total_Customers"})
                    .sort_values("Total_Customers", ascending=False)
                )

                fig_branch = px.bar(
                    branch_summary,
                    x="Branch",
                    y="Total_Customers",
                    text="Total_Customers",
                    color="Total_Customers",
                    color_continuous_scale=[
                        [0.0, "#DCFCE7"],
                        [0.25, "#86EFAC"],
                        [0.5, "#4ADE80"],
                        [0.75, "#22C55E"],
                        [1.0, "#166534"],
                    ],
                    title=f"Customer Count by Branch ({default_overview_date})",
                )

                fig_branch.update_traces(
                    textposition="outside",
                    marker_line_color="white",
                    marker_line_width=1.2,
                    opacity=0.95,
                    hovertemplate="<b>Branch:</b> %{x}<br><b>Total Customers:</b> %{y}<extra></extra>",
                )

                fig_branch.update_layout(
                    height=430,
                    showlegend=False,
                    plot_bgcolor="rgba(0,0,0,0)",
                    paper_bgcolor="rgba(0,0,0,0)",
                    coloraxis_showscale=False,
                    title={
                        "text": f"Customer Count by Branch ({default_overview_date})",
                        "x": 0.5,
                        "xanchor": "center",
                        "font": {"size": 22, "color": "#14532D"},
                    },
                    xaxis_title="Branch",
                    yaxis_title="Number of Customers",
                    font={"size": 14, "color": "#1F2937"},
                    margin=dict(t=70, b=70, l=40, r=30),
                )

                fig_branch.update_xaxes(
                    tickangle=0,
                    showgrid=False,
                    categoryorder="total descending",
                )

                fig_branch.update_yaxes(
                    showgrid=True,
                    gridcolor="rgba(20, 83, 45, 0.08)",
                    zeroline=False,
                )

                st.plotly_chart(fig_branch, width="stretch")

                with st.expander("📋 Branch Summary Table"):
                    st.table(branch_summary)
            else:
                st.info("No branch summary available for overview chart.")

            branch_kpi = build_branch_sales_kpi(overview_df)
            st.markdown(
                """
                <div class="kpi-shell">
                    <h4>🏆 Sales Key Performance Indicator</h4>
                    <p>
                        Branch score is based on completeness of Name, Tel, Bank, Business,
                        Amount, Interest, Loan Type, Tenure, Maturity, and Potential.
                    </p>
                </div>
                """,
                unsafe_allow_html=True,
            )

            if not branch_kpi.empty:
                kpi_chart_df = branch_kpi.sort_values(
                    ["KPI_Score", "Total_Customers"], ascending=[True, True]
                )
                fig_kpi = px.bar(
                    kpi_chart_df,
                    x="KPI_Score",
                    y="Branch",
                    orientation="h",
                    text="KPI_Score",
                    color="KPI_Score",
                    color_continuous_scale=[
                        [0.0, "#fca5a5"],
                        [0.45, "#facc15"],
                        [1.0, "#16a34a"],
                    ],
                    title="Branch Information Quality Score (Highest to Lowest)",
                )
                fig_kpi.update_traces(
                    texttemplate="%{text}/100",
                    textposition="outside",
                    marker_line_color="white",
                    marker_line_width=1,
                )
                fig_kpi.update_layout(
                    height=max(320, 34 * len(kpi_chart_df) + 130),
                    showlegend=False,
                    coloraxis_showscale=False,
                    plot_bgcolor="rgba(0,0,0,0)",
                    paper_bgcolor="rgba(0,0,0,0)",
                    margin=dict(t=70, b=35, l=20, r=15),
                    xaxis_title="KPI Score (1 - 100)",
                    yaxis_title="Branch",
                )
                fig_kpi.update_xaxes(range=[0, 100], showgrid=True, gridcolor="rgba(22, 101, 52, 0.08)")
                fig_kpi.update_yaxes(showgrid=False)
                st.plotly_chart(fig_kpi, width="stretch")
                st.caption("Quick visual only: branches ranked by information quality score.")
            else:
                st.info("No branch KPI data available yet.")

            # =========================
            # FILTERS BELOW CHART
            # =========================
            st.markdown("### 🔍 Drill-Down Filters")

            if "Source_Channel" in display_df.columns:
                all_branches = sorted(
                    display_df["Source_Channel"]
                    .dropna()
                    .astype(str)
                    .str.strip()
                    .unique()
                    .tolist()
                )
            else:
                all_branches = []

            filter_col1, filter_col2, filter_col3 = st.columns(3)

            with filter_col1:
                selected_branch = st.selectbox(
                    "📍 Presentation Branch",
                    ["All"] + all_branches,
                    index=0,
                )

            with filter_col2:
                selected_status = st.selectbox(
                    "👤 Customer Status",
                    ["All", "ST", "AP", "OP", "NI", "Others"],
                    index=0,
                )

            with filter_col3:
                date_filter_type = st.radio(
                    "📅 Date Filter",
                    ["All Dates", "Today", "Date Range"],
                    horizontal=True,
                )

                if date_filter_type == "All Dates":
                    start_date = min_date
                    end_date = max_date
                elif date_filter_type == "Today":
                    start_date = today
                    end_date = today
                else:
                    start_date = st.date_input(
                        "From:",
                        min_date,
                        min_value=min_date,
                        max_value=max_date,
                        key="start_date_filter",
                    )
                    end_date = st.date_input(
                        "To:",
                        max_date,
                        min_value=min_date,
                        max_value=max_date,
                        key="end_date_filter",
                    )

            # =========================
            # DETAIL FILTERED DATA
            # =========================
            filtered_df = display_df.copy()

            if selected_status != "All" and "Status" in filtered_df.columns:
                filtered_df = filtered_df[
                    filtered_df["Status"]
                    .astype(str)
                    .apply(categorize_status_category)
                    .str.upper()
                    == selected_status
                ]

            if selected_branch != "All" and "Source_Channel" in filtered_df.columns:
                filtered_df = filtered_df[
                    filtered_df["Source_Channel"].astype(str).str.strip()
                    == selected_branch
                ]

            if "Message_Date" in filtered_df.columns:
                filtered_df = filtered_df[
                    (filtered_df["Message_Date"].dt.date >= start_date)
                    & (filtered_df["Message_Date"].dt.date <= end_date)
                ]

            # =========================
            # KPI
            # =========================
            total_customers = len(filtered_df)
            status_counts = {"ST": 0, "AP": 0, "OP": 0, "NI": 0, "Others": 0}
            if "Status" in filtered_df.columns:
                for status_value in filtered_df["Status"].astype(str):
                    category = categorize_status_category(status_value)
                    if category in status_counts:
                        status_counts[category] += 1

            st.markdown("### 📈 Filtered Summary")

            m1, m2, m3, m4, m5, m6 = st.columns(6)
            with m1:
                st.metric("Total Customers", total_customers)
            with m2:
                st.metric(
                    "Study initiated (ST)",
                    status_counts["ST"],
                    delta=(f"{(status_counts['ST'] / total_customers * 100):.1f}%"
                           if total_customers else "0%"),
                )
            with m3:
                st.metric("Interested - Appointment (AP)", status_counts["AP"])
            with m4:
                st.metric("Open for more information (OP)", status_counts["OP"])
            with m5:
                st.metric("Not Interested (NI)", status_counts["NI"])
            with m6:
                st.metric("Others", status_counts["Others"])

            st.markdown(f"### 👥 Showing {len(filtered_df)} Customers")

            customer_display_df = pd.DataFrame()
            if len(filtered_df) > 0:
                visible_columns = [
                    "RM",
                    "Name",
                    "Tel",
                    "Bank",
                    "Business",
                    "Amount",
                    "Interest",
                    "Loan_Type",
                    "Tenure",
                    "Maturity",
                    "Potential_Level",
                    "Potential_Product",
                    "Status",
                    "Remark",
                ]
                visible_columns = [
                    c for c in visible_columns if c in filtered_df.columns
                ]

                customer_display_df = filtered_df[visible_columns].copy()

                if "Tel" in customer_display_df.columns:
                    customer_display_df["Tel"] = customer_display_df["Tel"].map(
                        lambda tel: (
                            f'{tel}<span style="float: right; color: #166534; '
                            f'font-weight: 800; margin-left: 12px;">🔢 '
                            f'{int(tel_counts_all_dates.get(normalize_tel_for_count(tel), 0))}</span>'
                            if normalize_tel_for_count(tel)
                            else str(tel)
                        )
                    )

                if "Potential_Level" in customer_display_df.columns:
                    sort_order = {"H": 1, "M": 2, "L": 3}
                    customer_display_df["Potential_Level_Order"] = (
                        customer_display_df["Potential_Level"]
                        .astype(str)
                        .str.strip()
                        .str.upper()
                        .map(sort_order)
                        .fillna(4)
                    )
                else:
                    customer_display_df["Potential_Level_Order"] = 4

                info_columns = [
                    c
                    for c in [
                        "Amount",
                        "Bank",
                        "Interest",
                        "Loan_Type",
                        "Tenure",
                        "Maturity",
                    ]
                    if c in customer_display_df.columns
                ]

                if info_columns:
                    customer_display_df["Info_Score"] = customer_display_df[
                        info_columns
                    ].apply(
                        lambda row: sum(
                            bool(str(x).strip()) and str(x).strip().lower() != "nan"
                            for x in row
                        ),
                        axis=1,
                    )
                else:
                    customer_display_df["Info_Score"] = 0

                customer_display_df = customer_display_df.sort_values(
                    by=["Potential_Level_Order", "Info_Score"],
                    ascending=[True, False],
                )

                customer_display_df = customer_display_df.drop(
                    columns=["Potential_Level_Order", "Info_Score"]
                )

                # Add a simple viewer-friendly sequence after sorting so the
                # displayed order is always numbered consecutively from 1.
                customer_display_df.insert(
                    0, "No.", range(1, len(customer_display_df) + 1)
                )

                customer_display_df = customer_display_df.rename(
                    columns={
                        "Name": "Customer Name",
                        "Potential_Level": "Potential",
                        "Potential_Product": "Product",
                        "Loan_Type": "Loan Type",
                    }
                )

                maximum_table_rows = 150
                table_display_df = customer_display_df.head(maximum_table_rows).copy()
                st.caption(
                    f"Showing {len(table_display_df):,} of {len(customer_display_df):,} "
                    "matching customers (maximum 150 rows)."
                )

                styled_df = style_sales_dataframe(table_display_df)
                table_html = styled_df.to_html(escape=False)
                st.write(table_html, unsafe_allow_html=True)

                st.markdown("### 🚀 Sales Actions")

                c1, c2, c3, c4 = st.columns(4)

                with c1:
                    csv = make_csv_download(filtered_df)
                    st.download_button(
                        label="📥 Download Filtered CSV",
                        data=csv,
                        file_name="filtered_customer_portfolio.csv",
                        mime="text/csv; charset=utf-8",
                        width="stretch",
                    )

                with c2:
                    excel_filtered = make_excel_download(filtered_df)
                    st.download_button(
                        label="📥 Download Filtered Excel",
                        data=excel_filtered,
                        file_name="filtered_customer_portfolio.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                    )

                with c3:
                    csv_full = make_csv_download(customer_display_df)
                    st.download_button(
                        label="📥 Download Full CSV",
                        data=csv_full,
                        file_name="full_customer_portfolio.csv",
                        mime="text/csv; charset=utf-8",
                        width="stretch",
                    )

                with c4:
                    excel_full = make_excel_download(customer_display_df)
                    st.download_button(
                        label="📥 Download Full Excel",
                        data=excel_full,
                        file_name="full_customer_portfolio.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        width="stretch",
                    )

                refresh_col = st.columns(1)[0]
                with refresh_col:
                    if st.button("🔄 Refresh Data", width="stretch"):
                        st.rerun()

                st.markdown("### 💡 Quick Insights")

                q1, q2, q3 = st.columns(3)

                with q1:
                    st.info(
                        f"**Study initiated (ST):** {status_counts['ST']} customers are already in progress"
                    )

                with q2:
                    if (
                        "Business" in filtered_df.columns
                        and not filtered_df["Business"].dropna().empty
                    ):
                        top_business = filtered_df["Business"].mode()
                        if len(top_business) > 0:
                            st.info(f"**Top Business:** {top_business.iloc[0]}")

                with q3:
                    if (
                        "Loan_Type" in filtered_df.columns
                        and not filtered_df["Loan_Type"].dropna().empty
                    ):
                        popular_loan = filtered_df["Loan_Type"].mode()
                        if len(popular_loan) > 0:
                            st.info(f"**Popular Product:** {popular_loan.iloc[0]}")

            else:
                st.warning(
                    "No customers match the selected filters. Try adjusting your criteria."
                )

            render_telegram_daily_report(
                customer_display_df,
                selected_branch,
                selected_status,
                date_filter_type,
                start_date,
                end_date,
            )

        else:
            if "google_sheets_error" not in st.session_state:
                st.info(
                    "💡 No customer data available. Please ensure data is pushed to Google Sheets first."
                )

            with st.expander("🆕 How to get started"):
                st.markdown(
                    """
                    **For Sales Team Presentation:**
                    1. Ensure customer data is pushed to Google Sheets via the sync process
                    2. Data should include: Customer Name, Phone, Business Type, Potential Level
                    3. Contact admin if you need access to the Google Sheet

                    **Required Columns for Optimal Presentation:**
                    - Customer_Name
                    - Phone_Number
                    - Biz_Type
                    - Potential
                    - Amount
                    - Loan_Type
                    """
                )

    st.markdown("---")
    st.markdown(
        "<div style='text-align: center; color: #6c757d; margin-top: 30px;'>"
        "Sales Performance Dashboard • CMCB Bank"
        "</div>",
        unsafe_allow_html=True,
    )


if __name__ == "__main__":
    main()
