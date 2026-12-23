import argparse
import sys
from pathlib import Path

from openpyxl import Workbook

project_root = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(project_root))

from modules.config import INPUT_DIR, LOG_DIR
from modules.logger import get_logger


logger = get_logger("identity_create_offboarding_template", LOG_DIR)

DEFAULT_TEMPLATE_FILE = INPUT_DIR / "user_offboarding.xlsx"
HEADERS = [
    "UserIdentifier",
    "SharedMailboxAccessRecipients",
    "Notes",
]


def parse_args():
    parser = argparse.ArgumentParser(
        description="Create the Excel template used for user offboarding."
    )
    parser.add_argument(
        "--template-file",
        type=Path,
        default=DEFAULT_TEMPLATE_FILE,
        help="Excel template file to create or refresh.",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    args.template_file.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Offboarding"

    for column_index, header in enumerate(HEADERS, start=1):
        sheet.cell(row=1, column=column_index, value=header)

    sheet["A2"] = "alex.reader@example.com"
    sheet["B2"] = "manager@example.com; approver@example.com"
    sheet["C2"] = "Optional notes"

    widths = {
        "A": 36,
        "B": 56,
        "C": 32,
    }

    for column_letter, width in widths.items():
        sheet.column_dimensions[column_letter].width = width

    workbook.save(args.template_file)
    logger.info(f"Created offboarding template at {args.template_file}")


if __name__ == "__main__":
    main()
