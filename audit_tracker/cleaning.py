"""Convert Excel values to consistent types.

Cleaning never guesses. A value that cannot be converted becomes None, and its
column is listed in "format_errors" so that the rules can reject the row.
"""

from datetime import date, datetime

from audit_tracker.config import STATUSES

# Explicit formats only. Letting pandas guess can swap the day and the month.
TEXT_DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y")
STATUS_BY_NAME = {status.casefold(): status for status in STATUSES}
DATE_COLUMNS = {"audit_date", "due_date", "event_date"}
TEXT_COLUMNS = {"description", "comment"}


def clean_text(value) -> str | None:
    """Remove extra spaces. Blank text becomes None."""
    if value is None:
        return None
    return " ".join(str(value).split()) or None


def clean_code(value) -> str | None:
    """Clean a code and use uppercase. Excel may store 5 as 5.0."""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = clean_text(value)
    return text.upper() if text else None


def clean_status(value) -> str | None:
    """Ignore case in known statuses. Keep unknown text so the rules can report it."""
    text = clean_text(value)
    return STATUS_BY_NAME.get(text.casefold(), text) if text else None


def clean_date(value) -> date | None:
    """Accept real Excel dates, ISO text (2026-10-05), or dd/mm/yyyy text."""
    if isinstance(value, datetime):  # check first: a datetime is also a date
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for text_format in TEXT_DATE_FORMATS:
            try:
                return datetime.strptime(value.strip(), text_format).date()
            except ValueError:
                continue
    return None


def clean_row(raw: dict) -> dict:
    """Return a clean copy of one Excel row and list the invalid columns."""
    clean, format_errors = {}, []
    for column, value in raw.items():
        if column == "row_number":
            clean[column] = value
        elif column in DATE_COLUMNS:
            clean[column] = clean_date(value)
            if clean[column] is None and clean_text(value) is not None:
                format_errors.append(column)
        elif column == "new_status":
            clean[column] = clean_status(value)
        elif column in TEXT_COLUMNS:
            clean[column] = clean_text(value)
        else:
            clean[column] = clean_code(value)
    clean["format_errors"] = format_errors
    return clean
