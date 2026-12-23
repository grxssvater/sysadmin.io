import argparse
import sys
from pathlib import Path
from datetime import datetime, timezone

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.config import LOG_DIR, identity_app_config
from modules.graph_client import GraphClient
from modules.logger import get_logger
from modules.reporting import default_report_path, save_dataframe


logger = get_logger("identity_export_external_users_report", LOG_DIR)


SELECT_FIELDS = [
    "id",
    "displayName",
    "userPrincipalName",
    "mail",
    "userType",
    "accountEnabled",
    "createdDateTime",
    "externalUserState",
    "externalUserStateChangeDateTime",
    "companyName",
    "department",
    "jobTitle",
]


def parse_args():
    parser = argparse.ArgumentParser(
        description="Export current external invited users to a formatted Excel report."
    )
    parser.add_argument(
        "--report-file",
        type=Path,
        default=default_report_path("identity", "external_invited_users_report"),
    )
    return parser.parse_args()


def utc_now_label():
    return datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")


def normalize_guest(user):
    return {
        "Display Name": user.get("displayName"),
        "User Principal Name": user.get("userPrincipalName"),
        "Email": user.get("mail"),
        "Invitation State": user.get("externalUserState") or "Unknown",
        "Account Enabled": user.get("accountEnabled"),
        "Company": user.get("companyName"),
        "Department": user.get("department"),
        "Job Title": user.get("jobTitle"),
        "Created Date": user.get("createdDateTime"),
        "Invitation State Changed": user.get("externalUserStateChangeDateTime"),
        "User Type": user.get("userType"),
        "Object Id": user.get("id"),
    }


def get_external_users(client):
    query = (
        "/users?$top=999"
        "&$filter=userType eq 'Guest'"
        f"&$select={','.join(SELECT_FIELDS)}"
    )
    return client.paginate(query)


def write_summary_sheet(workbook, detail_df, generated_at):
    sheet = workbook.create_sheet("Summary", 0)
    sheet.sheet_view.showGridLines = False

    accepted_count = int((detail_df["Invitation State"] == "Accepted").sum())
    pending_count = int((detail_df["Invitation State"] == "PendingAcceptance").sum())
    enabled_count = int((detail_df["Account Enabled"] == True).sum())
    disabled_count = int((detail_df["Account Enabled"] == False).sum())

    summary_rows = [
        ["External Invited Users Report", ""],
        ["Generated", generated_at],
        ["Total External Users", len(detail_df)],
        ["Accepted Invitations", accepted_count],
        ["Pending Acceptance", pending_count],
        ["Enabled Accounts", enabled_count],
        ["Disabled Accounts", disabled_count],
    ]

    for row in summary_rows:
        sheet.append(row)

    title_fill = PatternFill("solid", fgColor="1F4E78")
    label_fill = PatternFill("solid", fgColor="D9EAF7")
    border = Border(bottom=Side(style="thin", color="A6A6A6"))

    sheet["A1"].font = Font(bold=True, color="FFFFFF", size=16)
    sheet["A1"].fill = title_fill
    sheet["B1"].fill = title_fill
    sheet.merge_cells("A1:B1")

    for row in range(2, len(summary_rows) + 1):
        sheet[f"A{row}"].font = Font(bold=True, color="1F2937")
        sheet[f"A{row}"].fill = label_fill
        sheet[f"A{row}"].border = border
        sheet[f"B{row}"].border = border

    sheet.column_dimensions["A"].width = 28
    sheet.column_dimensions["B"].width = 32

    sheet["A10"] = "Notes"
    sheet["A10"].font = Font(bold=True, color="1F2937")
    sheet["A11"] = "External users are Entra ID users where userType is Guest."
    sheet["A12"] = "PendingAcceptance means the invitation has not yet been redeemed."
    sheet.merge_cells("A11:B11")
    sheet.merge_cells("A12:B12")


def format_detail_sheet(workbook, detail_df):
    sheet = workbook["External Users"]
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    thin_border = Border(bottom=Side(style="thin", color="D9E2F3"))

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    widths = {
        "A": 26,
        "B": 44,
        "C": 34,
        "D": 22,
        "E": 16,
        "F": 24,
        "G": 22,
        "H": 24,
        "I": 24,
        "J": 26,
        "K": 14,
        "L": 40,
    }

    for column, width in widths.items():
        sheet.column_dimensions[column].width = width

    accepted_fill = PatternFill("solid", fgColor="E2F0D9")
    pending_fill = PatternFill("solid", fgColor="FFF2CC")
    disabled_fill = PatternFill("solid", fgColor="FCE4D6")

    for row in range(2, sheet.max_row + 1):
        state = sheet[f"D{row}"].value
        account_enabled = sheet[f"E{row}"].value

        if state == "Accepted":
            sheet[f"D{row}"].fill = accepted_fill
        elif state == "PendingAcceptance":
            sheet[f"D{row}"].fill = pending_fill

        if account_enabled is False:
            sheet[f"E{row}"].fill = disabled_fill

        for cell in sheet[row]:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = thin_border

    if sheet.max_row >= 2:
        table = Table(displayName="ExternalUsersTable", ref=sheet.dimensions)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        sheet.add_table(table)


def apply_workbook_formatting(report_file, detail_df, generated_at):
    workbook = load_workbook(report_file)
    format_detail_sheet(workbook, detail_df)
    write_summary_sheet(workbook, detail_df, generated_at)
    workbook.save(report_file)


def main():
    args = parse_args()
    generated_at = utc_now_label()
    client = GraphClient(identity_app_config())
    users = get_external_users(client)
    detail_df = pd.DataFrame([normalize_guest(user) for user in users])

    if detail_df.empty:
        detail_df = pd.DataFrame(columns=list(normalize_guest({}).keys()))

    report_file = save_dataframe(detail_df, args.report_file)
    workbook = load_workbook(report_file)
    workbook.active.title = "External Users"
    workbook.save(report_file)
    apply_workbook_formatting(report_file, detail_df, generated_at)

    logger.info(f"Exported {len(detail_df)} external users to {report_file}")


if __name__ == "__main__":
    main()
