from pathlib import Path
from datetime import datetime
import re
import pandas as pd

from modules.config import REPORT_DIR


TIMESTAMP_PATTERN = re.compile(r"_\d{8}_\d{6}$")
ANSI_PATTERN = re.compile(r"\x1b\[[0-?]*[ -/]*[@-~]")
EXCEL_CONTROL_PATTERN = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def safe_report_value(value):
    """Keep error reports readable and valid when a subprocess emits ANSI text."""
    if isinstance(value, str):
        return EXCEL_CONTROL_PATTERN.sub("", ANSI_PATTERN.sub("", value))
    return value


def timestamped_path(path: Path) -> Path:
    if TIMESTAMP_PATTERN.search(path.stem):
        return path

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return path.with_name(f"{path.stem}_{timestamp}{path.suffix}")


def save_dataframe(
    df: pd.DataFrame,
    report_file: Path,
    include_timestamp: bool = True,
) -> Path:
    output_file = timestamped_path(report_file) if include_timestamp else report_file
    output_file.parent.mkdir(parents=True, exist_ok=True)
    df = df.map(safe_report_value)

    try:
        if output_file.suffix.lower() == ".csv":
            df.to_csv(output_file, index=False)
        else:
            df.to_excel(output_file, index=False)
        return output_file
    except PermissionError:
        fallback_file = timestamped_path(output_file)
        if fallback_file.suffix.lower() == ".csv":
            df.to_csv(fallback_file, index=False)
        else:
            df.to_excel(fallback_file, index=False)
        return fallback_file


def default_report_path(workload: str, report_name: str, suffix: str = ".xlsx") -> Path:
    return REPORT_DIR / workload / f"{report_name}{suffix}"


def load_tabular_input(input_file: Path) -> pd.DataFrame:
    extension = input_file.suffix.lower()

    if extension == ".csv":
        return pd.read_csv(input_file)

    if extension in [".xlsx", ".xls"]:
        return pd.read_excel(input_file)

    raise ValueError("Input file must be a .csv, .xlsx, or .xls file.")
