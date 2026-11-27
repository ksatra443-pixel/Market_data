"""PDF reporting and local Telegram delivery for dashboard records.

Run this file after configuring the local report settings below:
    python telegram_reporting.py

You can override the branch/date with command-line options:
    python telegram_reporting.py --branch NRD --date 2026-11-04
"""

from __future__ import annotations

import argparse
import html
import os
import re
from collections.abc import Mapping
from datetime import date, datetime
from functools import partial
from io import BytesIO
from pathlib import Path
import sys
import tomllib
from typing import Any
import unicodedata
from xml.sax.saxutils import escape

import gspread
import pandas as pd
import requests
from google.oauth2.service_account import Credentials
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
from reportlab.platypus.doctemplate import LayoutError
from reportlab.pdfgen import canvas


# LOCAL REPORT SETTINGS
# Edit these values to run this file directly without command-line arguments.
REPORT_BRANCH = "ALL"
REPORT_DATE = "2026-11-27"
REPORT_STATUS = "All"
REPORT_COLUMNS = (
    "No.",
    "RM",
    "Customer Name",
    "Tel",
    "Bank",
    "Business",
    "Amount",
    "Interest",
    "Loan Type",
    "Tenure",
    "Maturity",
    "Potential",
    "Product",
    "Status",
    "Remark",
)

# Set this to a service-account JSON filename/path, or leave empty to use
# GOOGLE_APPLICATION_CREDENTIALS or the [service_account] section in secrets.toml.
CREDENTIALS_FILE = ""

# Approved destinations used when Streamlit secrets do not define a mapping.
TELEGRAM_BRANCH_GROUPS: dict[str, str] = {}


class TelegramConfigurationError(ValueError):
    """Raised when a branch destination or bot configuration is invalid."""


class TelegramDeliveryError(RuntimeError):
    """Raised when the Telegram Bot API does not confirm report delivery."""


class PDFReportError(RuntimeError):
    """Raised when report contents cannot be rendered as a PDF."""


def get_telegram_chat_id(branch: str, branch_groups: Mapping[str, Any]) -> str:
    """Return the configured numeric Telegram destination for one branch."""
    if not branch or branch.strip().lower() == "all":
        raise TelegramConfigurationError(
            "Select a specific branch before sending a Telegram report."
        )
    if not isinstance(branch_groups, Mapping):
        raise TelegramConfigurationError(
            "Branch Telegram groups are missing or incorrectly configured."
        )

    configured_id = branch_groups.get(branch)
    if configured_id is None or not str(configured_id).strip():
        raise TelegramConfigurationError(
            f"No Telegram group is configured for branch {branch}."
        )

    chat_id = str(configured_id).strip()
    if not re.fullmatch(r"-?\d+", chat_id):
        raise TelegramConfigurationError(
            f"The Telegram group configured for branch {branch} is invalid. "
            "Use its numeric Telegram group ID."
        )
    return chat_id


def get_telegram_api_credentials(
    secrets: Mapping[str, Any] | None = None,
    environment: Mapping[str, str] | None = None,
) -> tuple[int, str]:
    """Load Telegram API credentials from Streamlit secrets or environment."""
    secret_values = secrets or {}
    environment_values = os.environ if environment is None else environment
    api_id_value = environment_values.get("TELEGRAM_API_ID") or secret_values.get(
        "TELEGRAM_API_ID"
    )
    api_hash_value = environment_values.get("TELEGRAM_API_HASH") or secret_values.get(
        "TELEGRAM_API_HASH"
    )
    if api_id_value is None or api_hash_value is None:
        raise TelegramConfigurationError(
            "Configure TELEGRAM_API_ID and TELEGRAM_API_HASH in Streamlit secrets "
            "or environment variables."
        )
    try:
        api_id = int(api_id_value)
    except (TypeError, ValueError) as exc:
        raise TelegramConfigurationError(
            "TELEGRAM_API_ID must be a positive integer."
        ) from exc
    api_hash = str(api_hash_value).strip()
    if api_id <= 0 or not api_hash:
        raise TelegramConfigurationError(
            "Configure a positive TELEGRAM_API_ID and a non-empty "
            "TELEGRAM_API_HASH."
        )
    return api_id, api_hash


def build_telegram_message(
    branch: str, reporting_period: str, total_records: int
) -> str:
    """Build the report caption in the required Telegram message format."""
    safe_branch = html.escape(branch)
    safe_period = html.escape(reporting_period)
    return (
        "📊 <b>Daily Branch Records</b>\n\n"
        f"📍 Branch: {safe_branch}\n\n"
        f"📅 Date: {safe_period}\n\n" 
        f"👥 Total Records: {total_records}\n\n"
        "📎 Please find the attached PDF file containing the complete branch records to review before Presentation."
    )


def build_report_filename(branch: str, start_date: date, end_date: date) -> str:
    safe_branch = re.sub(r"[^A-Za-z0-9_-]+", "_", branch).strip("_") or "Branch"
    date_part = start_date.strftime("%Y%m%d")
    if end_date != start_date:
        date_part += f"_{end_date.strftime('%Y%m%d')}"
    return f"Daily_Branch_Records_{safe_branch}_{date_part}.pdf"


def load_local_configuration(
    config_path: Path | None = None,
    credentials_file: Path | None = None,
) -> tuple[str, Mapping[str, Any], Mapping[str, Any] | Path]:
    """Load Telegram and Google credentials from environment or local secrets."""
    config_path = config_path or Path(__file__).parent / ".streamlit" / "secrets.toml"
    try:
        config = tomllib.loads(config_path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        config = {}
    except (OSError, tomllib.TOMLDecodeError) as exc:
        raise TelegramConfigurationError(
            "The local Streamlit secrets file could not be read. Check its TOML format."
        ) from exc

    bot_token = os.environ.get("TELEGRAM_BOT_TOKEN") or config.get(
        "TELEGRAM_BOT_TOKEN", ""
    )
    branch_groups = config.get(
        "TELEGRAM_BRANCH_GROUPS",
        config.get("BRANCH_TELEGRAM_GROUPS", TELEGRAM_BRANCH_GROUPS),
    )
    credential_file = credentials_file or os.environ.get(
        "GOOGLE_APPLICATION_CREDENTIALS"
    ) or CREDENTIALS_FILE
    if credential_file:
        credential_path = Path(credential_file).expanduser()
        if not credential_path.is_absolute():
            credential_path = Path(__file__).resolve().parent / credential_path
        if not credential_path.is_file():
            raise TelegramConfigurationError(
                "Google service-account JSON file was not found. Check "
                "CREDENTIALS_FILE or GOOGLE_APPLICATION_CREDENTIALS."
            )
        service_account: Mapping[str, Any] | Path = credential_path
    else:
        service_account = config.get("service_account", {})
    if not isinstance(bot_token, str) or not bot_token.strip():
        raise TelegramConfigurationError(
            "Missing Telegram bot token. Set TELEGRAM_BOT_TOKEN in the environment "
            "or local .streamlit/secrets.toml."
        )
    if not isinstance(branch_groups, Mapping):
        raise TelegramConfigurationError(
            "Telegram branch destinations must be a mapping in local secrets."
        )
    if not isinstance(service_account, (Mapping, Path)) or not service_account:
        raise TelegramConfigurationError(
            "Google Sheets service-account credentials are missing from local "
            ".streamlit/secrets.toml."
        )
    return bot_token.strip(), branch_groups, service_account


def fetch_dashboard_source_data(
    service_account: Mapping[str, Any] | Path,
) -> pd.DataFrame:
    """Read the same Google Sheet and worksheet used by the Streamlit dashboard."""
    required_fields = {"type", "project_id", "private_key", "client_email"}
    try:
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive.file",
        ]
        if isinstance(service_account, Path):
            credentials = Credentials.from_service_account_file(
                str(service_account),
                scopes=scopes,
            )
        else:
            if not required_fields.issubset(service_account):
                raise TelegramConfigurationError(
                    "Google service-account credentials are incomplete. Update the "
                    "[service_account] section in .streamlit/secrets.toml."
                )
            credentials = Credentials.from_service_account_info(
                dict(service_account),
                scopes=scopes,
            )
        client = gspread.authorize(credentials)
        worksheet = client.open_by_key(
            "1wM7DTHizhg_A3h0qV3EhX4os4hk46uolW-ESQSJkgZs"
        ).worksheet("retail_data")
        rows = worksheet.get_all_records()
    except Exception as exc:
        if "Invalid JWT Signature" in str(exc):
            raise TelegramConfigurationError(
                "Google rejected the service-account signature. Replace the expired "
                "service-account key in .streamlit/secrets.toml and confirm the account "
                "still has access to the spreadsheet."
            ) from exc
        if isinstance(exc, gspread.SpreadsheetNotFound):
            raise TelegramConfigurationError(
                "The dashboard Google spreadsheet was not found or the service account "
                "does not have access to it."
            ) from exc
        raise TelegramConfigurationError(
            "Could not read the dashboard Google Sheet. Check the service-account "
            "credentials, spreadsheet access, worksheet name, and network connection."
        ) from exc

    if not rows:
        raise TelegramConfigurationError(
            "The dashboard Google Sheet contains no customer records."
        )
    return pd.DataFrame(rows)


def _dashboard_branch_code(branch_name: Any) -> str:
    if pd.isna(branch_name):
        return "Unknown"
    name = str(branch_name).strip()
    if name.endswith("BB_II"):
        return "BB_II"
    if len(name) >= 4 and name[-4:] in {"271M", "598M"}:
        return name[-4:]
    return name[-3:].strip() if len(name) >= 3 else name


def _dashboard_status_category(status_value: Any) -> str:
    status = str(status_value).strip().lower()
    if "not interested" in status or status == "ni":
        return "NI"
    if "appointment" in status or status == "ap":
        return "AP"
    if "open for more information" in status or (
        "open" in status
        and any(token in status for token in ("information", "info", "more"))
    ) or status == "op":
        return "OP"
    if "study initiated" in status or "study" in status or status == "st":
        return "ST"
    return "Others"


def _normalize_sender_id(value: Any) -> str:
    if pd.isna(value):
        return ""
    sender_id = str(value).strip().lower()
    sender_id = re.sub(r"\.0+$", "", sender_id)
    digits = re.sub(r"\D", "", sender_id)
    if digits.startswith("855"):
        digits = digits[3:]
    if digits.startswith("0") and len(digits) > 1:
        digits = digits[1:]
    return digits


def _add_standard_rm_name(source_df: pd.DataFrame) -> pd.DataFrame:
    """Derive the RM column using the same local mapping as the dashboard."""
    source_df = source_df.copy()
    source_df.columns = [str(column).strip() for column in source_df.columns]

    sender_id_aliases = {
        "sender_id",
        "sender id",
        "senderid",
        "sender-id",
    }
    sender_name_aliases = {
        "sender_name",
        "sender name",
        "sendername",
    }
    sender_id_column = next(
        (
            column
            for column in source_df.columns
            if column.lower() in sender_id_aliases
        ),
        None,
    )
    sender_name_column = next(
        (
            column
            for column in source_df.columns
            if column.lower() in sender_name_aliases
        ),
        None,
    )

    mapping_file = Path(__file__).with_name("RM_standard_name.xlsx")
    rm_by_sender_id: dict[str, str] = {}
    if mapping_file.is_file():
        try:
            mapping_df = pd.read_excel(mapping_file, sheet_name=0, dtype=str)
        except (OSError, ValueError, ImportError) as exc:
            raise TelegramConfigurationError(
                "Could not read the dashboard RM mapping workbook "
                "RM_standard_name.xlsx."
            ) from exc

        mapping_df.columns = [str(column).strip() for column in mapping_df.columns]
        mapping_id_column = next(
            (
                column
                for column in mapping_df.columns
                if column.lower() in sender_id_aliases
            ),
            None,
        )
        rm_name_aliases = {
            "rm_name",
            "rm name",
            "rmname",
            "standard_name",
            "standard name",
        }
        mapping_rm_column = next(
            (
                column
                for column in mapping_df.columns
                if column.lower() in rm_name_aliases
            ),
            None,
        )
        if mapping_id_column is not None and mapping_rm_column is not None:
            for sender_id, rm_name in zip(
                mapping_df[mapping_id_column],
                mapping_df[mapping_rm_column],
            ):
                normalized_id = _normalize_sender_id(sender_id)
                if normalized_id and pd.notna(rm_name) and str(rm_name).strip():
                    rm_by_sender_id[normalized_id] = str(rm_name).strip()

    if sender_id_column is not None:
        source_df["RM"] = source_df[sender_id_column].map(
            lambda value: rm_by_sender_id.get(_normalize_sender_id(value), "")
        )
    elif "RM" not in source_df.columns:
        source_df["RM"] = ""

    if sender_name_column is not None:
        missing_rm = source_df["RM"].isna() | (
            source_df["RM"].astype(str).str.strip() == ""
        )
        source_df.loc[missing_rm, "RM"] = source_df.loc[
            missing_rm, sender_name_column
        ].fillna("")
    return source_df


def prepare_dashboard_report_records(
    source_df: pd.DataFrame,
    branch: str,
    start_date: date,
    end_date: date,
    status: str = "All",
    columns: tuple[str, ...] = REPORT_COLUMNS,
) -> pd.DataFrame:
    """Apply the dashboard's filters, sort, and numbering to its source rows."""
    source_df = _add_standard_rm_name(source_df)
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
    available = [column for column in required_columns if column in source_df.columns]
    display_df = source_df[available].copy()

    if "Name" in display_df.columns:
        display_df = display_df[
            display_df["Name"].notna()
            & (display_df["Name"].astype(str).str.strip() != "")
        ]
    if "Sender_Name" in display_df.columns:
        display_df = display_df[
            ~display_df["Sender_Name"].astype(str).str.strip().isin(
                {"Zana MAM", "Khemra BUTH"}
            )
        ]
    if "Tel" in display_df.columns:
        def format_phone(value: Any) -> str:
            text = str(value).strip()
            digits = re.sub(r"\D", "", text)
            if not digits or text.lower() == "nan":
                return text
            return f"0{text}" if not digits.startswith("0") else text

        display_df["Tel"] = display_df["Tel"].map(format_phone)
    if "Amount" in display_df.columns:
        def format_amount(value: Any) -> str:
            if pd.isna(value) or str(value).strip() == "":
                return ""
            text = str(value).strip()
            if text.lower().endswith("k"):
                return text
            try:
                number = float(text.replace("$", "").replace(",", ""))
                return f"${number:,.2f}"
            except ValueError:
                return text

        display_df["Amount"] = display_df["Amount"].map(format_amount)
    if "Interest" in display_df.columns:
        def format_interest(value: Any) -> str:
            if pd.isna(value) or str(value).strip().lower() in {
                "",
                "nan",
                "none",
                "null",
            }:
                return ""
            text = str(value).strip().replace("%", "").strip()
            match = re.search(
                r"[-+]?\d*\.?\d+", text.replace(",", "").replace(" ", "")
            )
            return f"{float(match.group()):.1f}%" if match else ""

        display_df["Interest"] = display_df["Interest"].map(format_interest)
    if "Message_Date" in display_df.columns:
        display_df["Message_Date"] = pd.to_datetime(
            display_df["Message_Date"], errors="coerce"
        )

    filtered_df = display_df.copy()
    if status != "All" and "Status" in filtered_df.columns:
        filtered_df = filtered_df[
            filtered_df["Status"].astype(str).map(_dashboard_status_category).str.upper()
            == status.upper()
        ]
    if "Source_Channel" not in filtered_df.columns:
        raise TelegramConfigurationError(
            "The dashboard sheet has no Source_Channel column for branch filtering."
        )

    source_channels = filtered_df["Source_Channel"].fillna("").astype(str).str.strip()
    if branch in set(source_channels):
        filtered_df = filtered_df[source_channels == branch]
    else:
        filtered_df = filtered_df[
            source_channels.map(_dashboard_branch_code) == branch
        ]

    if "Message_Date" not in filtered_df.columns:
        raise TelegramConfigurationError(
            "The dashboard sheet has no Message_Date column for date filtering."
        )
    row_dates = filtered_df["Message_Date"].dt.date
    filtered_df = filtered_df[
        (row_dates >= start_date) & (row_dates <= end_date)
    ]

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
        column for column in visible_columns if column in filtered_df.columns
    ]
    table_df = filtered_df[visible_columns].copy()
    if table_df.empty:
        return pd.DataFrame(columns=list(columns))

    if "Potential_Level" in table_df.columns:
        table_df["Potential_Level_Order"] = (
            table_df["Potential_Level"]
            .astype(str)
            .str.strip()
            .str.upper()
            .map({"H": 1, "M": 2, "L": 3})
            .fillna(4)
        )
    else:
        table_df["Potential_Level_Order"] = 4
    info_columns = [
        column
        for column in (
            "Amount",
            "Bank",
            "Interest",
            "Loan_Type",
            "Tenure",
            "Maturity",
        )
        if column in table_df.columns
    ]
    if info_columns:
        table_df["Info_Score"] = table_df[info_columns].apply(
            lambda row: sum(
                bool(str(value).strip()) and str(value).strip().lower() != "nan"
                for value in row
            ),
            axis=1,
        )
    else:
        table_df["Info_Score"] = 0
    table_df = table_df.sort_values(
        by=["Potential_Level_Order", "Info_Score"],
        ascending=[True, False],
    ).drop(columns=["Potential_Level_Order", "Info_Score"])

    table_df.insert(0, "No.", range(1, len(table_df) + 1))
    table_df = table_df.rename(
        columns={
            "Name": "Customer Name",
            "Potential_Level": "Potential",
            "Potential_Product": "Product",
            "Loan_Type": "Loan Type",
        }
    )
    missing_columns = [column for column in columns if column not in table_df.columns]
    if missing_columns:
        raise TelegramConfigurationError(
            "Requested report column(s) are not available in the dashboard data: "
            + ", ".join(missing_columns)
        )
    return table_df[list(columns)].copy()


def _parse_cli_date(value: str) -> date:
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Dates must use YYYY-MM-DD format."
        ) from exc


def _build_cli_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Fetch the dashboard's filtered customer records, generate a PDF, "
            "and send it to the configured Telegram group."
        )
    )
    parser.add_argument(
        "--branch",
        default=REPORT_BRANCH,
        help=(
            "Branch code to send to one outlet, or ALL to send each outlet its own "
            f"report (default: {REPORT_BRANCH})."
        ),
    )
    date_group = parser.add_mutually_exclusive_group()
    date_group.add_argument(
        "--date",
        type=_parse_cli_date,
        help=(
            "Single reporting date in YYYY-MM-DD format "
            f"(default: {REPORT_DATE})."
        ),
    )
    date_group.add_argument(
        "--from-date",
        type=_parse_cli_date,
        help="First date in an inclusive date range.",
    )
    parser.add_argument(
        "--to-date",
        type=_parse_cli_date,
        help="Last date in an inclusive date range; required with --from-date.",
    )
    parser.add_argument(
        "--status",
        choices=("All", "ST", "AP", "OP", "NI", "Others"),
        default=REPORT_STATUS,
        help=f"Dashboard customer status filter (default: {REPORT_STATUS}).",
    )
    parser.add_argument(
        "--columns",
        default=",".join(REPORT_COLUMNS),
        help=f"Comma-separated dashboard columns (default: {','.join(REPORT_COLUMNS)}).",
    )
    parser.add_argument(
        "--credentials",
        type=Path,
        help="Google service-account JSON path (overrides CREDENTIALS_FILE).",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = _build_cli_parser()
    args = parser.parse_args(argv)
    if args.from_date is not None and args.to_date is None:
        parser.error("--to-date is required when using --from-date.")
    if args.to_date is not None and args.from_date is None:
        parser.error("--from-date is required when using --to-date.")

    configured_date = _parse_cli_date(REPORT_DATE)
    start_date = args.date or args.from_date or configured_date
    end_date = args.date or args.to_date or configured_date
    if start_date > end_date:
        parser.error("The start date must be on or before the end date.")

    branch = args.branch.strip()
    columns = tuple(column.strip() for column in args.columns.split(",") if column.strip())
    if not branch or not columns:
        parser.error("Branch and at least one report column are required.")

    active_branch: str | None = None
    try:
        bot_token, branch_groups, service_account = load_local_configuration(
            credentials_file=args.credentials
        )
        send_all = branch.upper() == "ALL"
        if send_all:
            if not isinstance(branch_groups, Mapping) or not branch_groups:
                raise TelegramConfigurationError(
                    "No branch Telegram destinations are configured."
                )
            selected_branches = list(branch_groups)
        else:
            selected_branches = [branch]

        routes: list[tuple[str, str, str]] = []
        for selected_branch in selected_branches:
            if not isinstance(selected_branch, str) or not selected_branch.strip():
                raise TelegramConfigurationError(
                    "Configured branch codes must be nonempty strings."
                )
            route_branch = _dashboard_branch_code(selected_branch)
            chat_id = get_telegram_chat_id(route_branch, branch_groups)
            routes.append((selected_branch, route_branch, chat_id))

        source_df = fetch_dashboard_source_data(service_account)
        period = (
            start_date.strftime("%d %B %Y")
            if start_date == end_date
            else f"{start_date.strftime('%d %B %Y')} – {end_date.strftime('%d %B %Y')}"
        )
        sent_count = 0
        skipped_count = 0
        for selected_branch, route_branch, chat_id in routes:
            active_branch = route_branch
            records = prepare_dashboard_report_records(
                source_df,
                selected_branch,
                start_date,
                end_date,
                args.status,
                columns,
            )
            if records.empty:
                if not send_all:
                    raise TelegramConfigurationError(
                        "No dashboard customer records matched this branch and filter."
                    )
                print(f"Skipped {route_branch}: no matching customer records.")
                skipped_count += 1
                continue

            pdf_content = generate_branch_pdf(records, route_branch, period)
            filename = build_report_filename(route_branch, start_date, end_date)
            message = build_telegram_message(route_branch, period, len(records))
            send_telegram_report(bot_token, chat_id, message, pdf_content, filename)
            print(
                f"Sent {len(records)} customer record(s) for {route_branch} "
                f"({period}) to its configured Telegram group as {filename}."
            )
            sent_count += 1

        if send_all and sent_count == 0:
            raise TelegramConfigurationError(
                "No dashboard customer records matched any configured branch "
                "for this filter."
            )
    except (
        TelegramConfigurationError,
        TelegramDeliveryError,
        PDFReportError,
    ) as exc:
        branch_context = f" for branch {active_branch}" if active_branch else ""
        print(f"Error{branch_context}: {exc}", file=sys.stderr)
        return 1

    if send_all:
        print(
            f"Finished all-branch report run: sent {sent_count} outlet(s), "
            f"skipped {skipped_count} with no matching records."
        )
    return 0


def send_telegram_report(
    bot_token: str,
    chat_id: str,
    message: str,
    pdf_content: bytes,
    filename: str,
) -> None:
    """Send the PDF and its formatted caption; raise unless Telegram confirms."""
    if not bot_token or not bot_token.strip():
        raise TelegramConfigurationError("The Telegram bot token is not configured.")
    if not re.fullmatch(r"-?\d+", str(chat_id).strip()):
        raise TelegramConfigurationError("The configured Telegram group ID is invalid.")

    try:
        response = requests.post(
            f"https://api.telegram.org/bot{bot_token.strip()}/sendDocument",
            data={
                "chat_id": str(chat_id).strip(),
                "caption": message,
                "parse_mode": "HTML",
            },
            files={"document": (filename, pdf_content, "application/pdf")},
            timeout=(10, 60),
        )
    except requests.exceptions.Timeout as exc:
        raise TelegramDeliveryError(
            "Telegram did not respond in time. Please try again."
        ) from exc
    except requests.exceptions.ConnectionError as exc:
        raise TelegramDeliveryError(
            "Unable to connect to Telegram. Check the network and try again."
        ) from exc
    except requests.exceptions.RequestException as exc:
        raise TelegramDeliveryError(
            "The Telegram report could not be sent. Please try again."
        ) from exc

    try:
        result = response.json()
    except ValueError as exc:
        raise TelegramDeliveryError(
            "Telegram returned an unreadable response. The report was not confirmed."
        ) from exc

    if response.ok and isinstance(result, dict) and result.get("ok") is True:
        return

    description = (
        str(result.get("description", "")).lower()
        if isinstance(result, dict)
        else ""
    )
    if response.status_code == 401:
        detail = "Telegram rejected the bot token. Check the configured token."
    elif "chat not found" in description:
        detail = (
            "Telegram could not find this group. Check its configured group ID "
            "and confirm the bot has been added."
        )
    elif response.status_code == 403 or any(
        phrase in description
        for phrase in ("not enough rights", "bot was kicked", "forbidden")
    ):
        detail = (
            "The bot is not a member of this group or lacks permission to send "
            "messages and documents."
        )
    else:
        response_description = (
            re.sub(r"[\x00-\x1f\x7f]+", " ", description).strip()[:300]
        )
        if response_description:
            detail = (
                f"Telegram API returned HTTP {response.status_code}: "
                f"{response_description}"
            )
        else:
            detail = (
                f"Telegram API returned HTTP {response.status_code} without an "
                "error description. Check the group configuration and try again."
            )
    raise TelegramDeliveryError(detail)


def _format_cell(value: Any) -> str:
    if value is None:
        return ""
    try:
        if bool(pd.isna(value)):
            return ""
    except (TypeError, ValueError):
        pass

    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.strftime("%d %B %Y")
    return str(value)


def _reportable_text(text: str) -> str:
    return "".join(
        character
        for character in text
        if unicodedata.category(character) != "Cf"
        and not 0xFE00 <= ord(character) <= 0xFE0F
        and not 0xE0100 <= ord(character) <= 0xE01EF
    )


def _find_report_fonts(required_text: str) -> tuple[str, dict[str, str]]:
    has_khmer = any(0x1780 <= ord(character) <= 0x17FF for character in required_text)
    cjk_fonts = [
        (Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"), 2),
        (Path("/usr/share/fonts/opentype/noto/NotoSansCJKsc-Regular.otf"), 0),
        (Path(r"C:\Windows\Fonts\simsun.ttc"), 0),
        (Path(r"C:\Windows\Fonts\simsunb.ttf"), 0),
    ]
    primary_paths = [
        (Path("/usr/share/fonts/truetype/noto/NotoSansKhmer-Regular.ttf"), 0),
        (Path("/usr/share/fonts/opentype/noto/NotoSansKhmer-Regular.ttf"), 0),
        (Path(r"C:\Windows\Fonts\LeelawUI.ttf"), 0),
        (Path(r"C:\Windows\Fonts\arial.ttf"), 0),
        (Path("/usr/share/fonts/truetype/msttcorefonts/Arial.ttf"), 0),
        (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"), 0),
        *cjk_fonts,
    ]
    if not has_khmer:
        primary_paths = [
            (Path(r"C:\Windows\Fonts\arial.ttf"), 0),
            (Path("/usr/share/fonts/truetype/msttcorefonts/Arial.ttf"), 0),
            (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"), 0),
            *cjk_fonts,
            *primary_paths,
        ]

    loaded_fonts: list[tuple[str, TTFont]] = []
    for path, subfont_index in dict.fromkeys(primary_paths):
        if not path.is_file():
            continue
        font = TTFont(
            f"BranchReportFont{len(loaded_fonts)}",
            str(path),
            subfontIndex=subfont_index,
        )
        loaded_fonts.append((font.fontName, font))

    if not has_khmer and all(ord(character) < 128 for character in required_text):
        return "Helvetica", {}

    def covers(font: TTFont, character: str) -> bool:
        return character.isspace() or ord(character) in font.face.charWidths

    primary = next(
        (
            (name, font)
            for name, font in loaded_fonts
            if all(covers(font, character) for character in required_text)
        ),
        None,
    )
    if primary is None:
        primary = next(
            (
                (name, font)
                for name, font in loaded_fonts
                if has_khmer and any(
                    0x1780 <= ord(character) <= 0x17FF
                    and covers(font, character)
                    for character in required_text
                )
            ),
            loaded_fonts[0] if loaded_fonts else None,
        )

    if primary is None:
        raise PDFReportError(
            "No Unicode PDF font is installed. Install Noto Sans Khmer or another "
            "Unicode font and try again."
        )

    primary_name, primary_font = primary
    fallback_paths = [
        (Path(r"C:\Windows\Fonts\seguisym.ttf"), 0),
        (Path(r"C:\Windows\Fonts\seguiemj.ttf"), 0),
        *cjk_fonts,
    ]
    fallback_fonts: list[tuple[str, TTFont]] = []
    for path, subfont_index in dict.fromkeys(fallback_paths):
        if not path.is_file():
            continue
        font = TTFont(
            f"BranchReportFallback{len(fallback_fonts)}",
            str(path),
            subfontIndex=subfont_index,
        )
        fallback_fonts.append((font.fontName, font))

    character_fonts: dict[str, str] = {}
    missing: set[str] = set()
    for character in set(required_text):
        if covers(primary_font, character):
            continue
        fallback = next(
            (
                (name, font)
                for name, font in fallback_fonts
                if covers(font, character)
            ),
            None,
        )
        if fallback is None:
            missing.add(character)
            continue
        character_fonts[character] = fallback[0]

    if missing:
        codepoints = ", ".join(
            f"U+{ord(character):04X}" for character in sorted(missing, key=ord)[:8]
        )
        raise PDFReportError(
            "No installed PDF font supports all characters in these records "
            f"(unsupported code points: {codepoints}). Install a font with the "
            "required language or symbol coverage and try again."
        )

    for _, font in [primary, *fallback_fonts]:
        pdfmetrics.registerFont(font)
    return primary_name, character_fonts


def _font_markup(text: str, primary_font: str, character_fonts: Mapping[str, str]) -> str:
    runs: list[tuple[str, list[str]]] = []
    for character in _reportable_text(text):
        font_name = character_fonts.get(character, primary_font)
        if not runs or runs[-1][0] != font_name:
            runs.append((font_name, []))
        runs[-1][1].append(character)
    return "".join(
        escape("".join(characters))
        if font_name == primary_font
        else f'<font name="{font_name}">{escape("".join(characters))}</font>'
        for font_name, characters in runs
    )


def _report_string_width(
    text: str,
    primary_font: str,
    character_fonts: Mapping[str, str],
    font_size: float,
) -> float:
    return sum(
        pdfmetrics.stringWidth(
            character,
            character_fonts.get(character, primary_font),
            font_size,
        )
        for character in _reportable_text(text)
    )


class _NumberedCanvas(canvas.Canvas):
    def __init__(self, *args: Any, branch: str, font_name: str, **kwargs: Any) -> None:
        super().__init__(*args, **kwargs)
        self.branch = branch
        self.font_name = font_name
        self._saved_page_states: list[dict[str, Any]] = []

    def showPage(self) -> None:
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self) -> None:
        page_count = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self._draw_footer(page_count)
            canvas.Canvas.showPage(self)
        canvas.Canvas.save(self)

    def _draw_footer(self, page_count: int) -> None:
        self.saveState()
        self.setStrokeColor(colors.HexColor("#9CA3AF"))
        self.setLineWidth(0.35)
        self.line(15 * mm, 12 * mm, landscape(A4)[0] - 15 * mm, 12 * mm)
        self.setFillColor(colors.HexColor("#4B5563"))
        self.setFont(self.font_name, 5.8)
        self.drawString(15 * mm, 7.5 * mm, f"DAILY BRANCH RECORDS | {self.branch}")
        self.drawCentredString(
            landscape(A4)[0] / 2,
            7.5 * mm,
            f"Page {self._pageNumber} of {page_count}",
        )
        self.drawRightString(
            landscape(A4)[0] - 15 * mm,
            7.5 * mm,
            "CONFIDENTIAL – FOR INTERNAL BANK USE ONLY",
        )
        self.restoreState()


def generate_branch_pdf(
    records: pd.DataFrame,
    branch: str,
    reporting_period: str,
    generated_at: datetime | None = None,
) -> bytes:
    """Render the supplied, already-filtered and ordered table without changing it."""
    if not isinstance(records, pd.DataFrame) or records.empty:
        raise PDFReportError("There are no customer records to include in the PDF.")
    if len(records.columns) == 0:
        raise PDFReportError("The customer table has no columns to include in the PDF.")

    try:
        headings = [str(column) for column in records.columns]
        formatted_rows = [
            [_format_cell(value) for value in row]
            for row in records.itertuples(index=False, name=None)
        ]
        generated_at = generated_at or datetime.now().astimezone()
        timestamp = generated_at.strftime("%d %B %Y %H:%M %Z").strip()
        all_text = "\n".join(
            [
                "DAILY BRANCH RECORDS",
                branch,
                reporting_period,
                timestamp,
                "CONFIDENTIAL – FOR INTERNAL BANK USE ONLY",
                *headings,
                *(value for row in formatted_rows for value in row),
            ]
        )
        all_text = _reportable_text(all_text)
        font_name, character_fonts = _find_report_fonts(all_text)

        styles = {
            "title": ParagraphStyle(
                "ReportTitle",
                fontName=font_name,
                fontSize=15,
                leading=18,
                textColor=colors.HexColor("#14532D"),
                alignment=TA_LEFT,
                spaceAfter=2,
            ),
            "meta": ParagraphStyle(
                "ReportMeta",
                fontName=font_name,
                fontSize=8,
                leading=11,
                textColor=colors.HexColor("#374151"),
                wordWrap="CJK",
            ),
            "header": ParagraphStyle(
                "TableHeader",
                fontName=font_name,
                fontSize=6.5,
                leading=7.5,
                textColor=colors.white,
                alignment=TA_LEFT,
                wordWrap="CJK",
            ),
            "cell": ParagraphStyle(
                "TableCell",
                fontName=font_name,
                fontSize=6.5,
                leading=8,
                textColor=colors.HexColor("#1F2937"),
                alignment=TA_LEFT,
                wordWrap="CJK",
            ),
        }

        page_width, _ = landscape(A4)
        usable_width = page_width - 30 * mm
        minimum_widths = [
            22 if column.strip().lower() in {"no.", "no"} else 34
            for column in headings
        ]
        if sum(minimum_widths) > usable_width:
            minimum = usable_width / len(headings)
            minimum_widths = [minimum] * len(headings)

        desired_widths: list[float] = []
        for column_index, heading in enumerate(headings):
            values = [heading] + [
                row[column_index] for row in formatted_rows
            ]
            measured = max(
                (
                    _report_string_width(
                        value[:60],
                        font_name,
                        character_fonts,
                        6.5,
                    )
                    for value in values
                ),
                default=0,
            )
            desired_widths.append(
                max(minimum_widths[column_index], min(measured + 10, 180))
            )

        extra_widths = [
            max(desired - minimum, 0)
            for desired, minimum in zip(desired_widths, minimum_widths)
        ]
        total_extra = sum(extra_widths)
        remaining_width = usable_width - sum(minimum_widths)
        if total_extra:
            column_widths = [
                minimum + remaining_width * extra / total_extra
                for minimum, extra in zip(minimum_widths, extra_widths)
            ]
        else:
            column_widths = [
                usable_width / len(headings) for _ in headings
            ]

        table_data = [
            [
                Paragraph(
                    f"<b>{_font_markup(heading, font_name, character_fonts)}</b>",
                    styles["header"],
                )
                for heading in headings
            ]
        ]
        table_data.extend(
            [
                Paragraph(
                    _font_markup(value, font_name, character_fonts).replace(
                        "\n", "<br/>"
                    ),
                    styles["cell"],
                )
                for value in row
            ]
            for row in formatted_rows
        )

        report_table = Table(
            table_data,
            colWidths=column_widths,
            repeatRows=1,
            splitByRow=1,
            splitInRow=1,
            hAlign="LEFT",
        )
        report_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0B4F3C")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -1), [
                        colors.white,
                        colors.HexColor("#F1F6F3"),
                    ]),
                    ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#B7C4BD")),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 3),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                    ("TOPPADDING", (0, 0), (-1, -1), 3),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ]
            )
        )

        story = [
            Paragraph("DAILY BRANCH RECORDS", styles["title"]),
            Paragraph(
                f"<b>Branch:</b> {escape(branch)}"
                f"&nbsp;&nbsp;&nbsp; <b>Reporting date:</b> {escape(reporting_period)}"
                f"&nbsp;&nbsp;&nbsp; <b>Total matching records:</b> {len(records):,}"
                f"&nbsp;&nbsp;&nbsp; <b>Generated:</b> {escape(timestamp)}",
                styles["meta"],
            ),
            Spacer(1, 5 * mm),
            report_table,
        ]

        buffer = BytesIO()
        document = SimpleDocTemplate(
            buffer,
            pagesize=landscape(A4),
            leftMargin=15 * mm,
            rightMargin=15 * mm,
            topMargin=12 * mm,
            bottomMargin=18 * mm,
            title=f"Daily Branch Records - {branch}",
            author="Branch Reporting",
        )
        document.build(
            story,
            canvasmaker=partial(
                _NumberedCanvas,
                branch=branch,
                font_name=font_name,
            ),
        )
        return buffer.getvalue()
    except PDFReportError:
        raise
    except (LayoutError, OSError, TypeError, ValueError, UnicodeError) as exc:
        raise PDFReportError(
            "The PDF could not be generated from the current customer records. "
            "Check for unsupported content and try again."
        ) from exc


if __name__ == "__main__":
    raise SystemExit(main())
