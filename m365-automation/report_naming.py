from datetime import date


MONTH_NAMES = (
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
)


def workbook_filename(report_date: date | str) -> str:
    parsed_date = (
        date.fromisoformat(report_date) if isinstance(report_date, str) else report_date
    )
    month = MONTH_NAMES[parsed_date.month - 1]
    return f"Email-Security-Report-{parsed_date.day:02d}-{month}-{parsed_date.year}.xlsx"
