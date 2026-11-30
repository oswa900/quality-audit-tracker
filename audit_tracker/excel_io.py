"""Read catalogs and Excel files, create the template, and write files safely."""

import csv
import os
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from audit_tracker.config import (
    AUDIT_TYPES, FINDING_COLUMNS, FINDINGS_SHEET, PRIORITIES, STATUSES,
    UPDATE_COLUMNS, UPDATES_SHEET,
)

TEMPLATE_LAST_ROW = 1000  # last row with drop-down lists and date checks
WIDE_COLUMNS = {"description": 50, "comment": 45, "new_status": 22, "detail": 50}

INSTRUCTIONS = [
    "Captura de hallazgos de auditoría (prototipo académico con datos ficticios)",
    "1. Escribe cada hallazgo nuevo en una fila de la hoja Hallazgos.",
    "2. Registra cada cambio de estado en la hoja Actualizaciones. No edites un "
    "hallazgo ni una actualización que ya se importó.",
    "3. Usa las listas. Sus opciones están en la hoja Listas.",
    "4. Usa un código único para cada hallazgo y actualización.",
    "5. Orden: Open > In Progress > Pending Verification > Closed.",
    "6. Para enviar una acción a verificación, agrega una referencia en evidence_ref.",
    "7. Para cerrar una acción o devolverla a In Progress, agrega un comentario. "
    "Debe hacerlo una persona distinta al responsable.",
    "Python revisa todas las reglas otra vez, aunque se peguen datos sin usar las listas.",
]


class FileError(Exception):
    """A file cannot be read or written, or it has the wrong structure."""


@dataclass(frozen=True)
class Catalogs:
    """Reference data. Each dictionary uses the code as its key."""

    areas: dict[str, dict]
    categories: dict[str, dict]
    people: dict[str, dict]


def _load_catalog(path: Path, columns: list[str]) -> dict[str, dict]:
    try:
        with open(path, newline="", encoding="utf-8-sig") as file:
            reader = csv.DictReader(file)
            if not set(columns) <= set(reader.fieldnames or []):
                raise FileError(f"{path.name} must contain: {', '.join(columns)}")
            rows = [
                {column: (row[column] or "").strip() for column in columns} for row in reader
            ]
    except (OSError, UnicodeDecodeError, csv.Error) as error:
        raise FileError(f"Cannot read {path.name}: {error}") from error

    catalog = {}
    for row in rows:
        row[columns[0]] = code = row[columns[0]].upper()
        if not all(row.values()) or code in catalog:
            raise FileError(f"{path.name} has blank values or repeated codes")
        catalog[code] = row
    if not catalog:
        raise FileError(f"{path.name} is empty")
    return catalog


def load_catalogs(folder: Path) -> Catalogs:
    """Read the catalogs. Their codes are the only ones the rules accept."""
    people = _load_catalog(
        folder / "people.csv", ["person_code", "person_name", "email", "role"]
    )
    if any(person["role"] not in ("owner", "quality") for person in people.values()):
        raise FileError("people.csv: role must be owner or quality")
    return Catalogs(
        areas=_load_catalog(folder / "areas.csv", ["area_code", "area_name"]),
        categories=_load_catalog(
            folder / "categories.csv", ["category_code", "category_name"]
        ),
        people=people,
    )


def _read_sheet(workbook, sheet_name: str, columns: list[str]) -> list[dict]:
    """Read one sheet and keep the Excel row number of each record."""
    if sheet_name not in workbook.sheetnames:
        raise FileError(f"Missing sheet: {sheet_name}")
    sheet = workbook[sheet_name]
    sheet.reset_dimensions()  # some tools save an incorrect sheet size
    rows = sheet.iter_rows(values_only=True)
    header = ["" if value is None else str(value).strip() for value in next(rows, ())]
    wrong = [column for column in columns if header.count(column) != 1]
    if wrong:
        raise FileError(f"{sheet_name}: missing or repeated columns: {', '.join(wrong)}")

    positions = [header.index(column) for column in columns]
    records = []
    for row_number, row in enumerate(rows, start=2):
        values = [row[i] if i < len(row) else None for i in positions]
        if any(value is not None and str(value).strip() for value in values):
            records.append({"row_number": row_number, **dict(zip(columns, values))})
    return records


def read_capture_file(path: Path) -> tuple[list[dict], list[dict]]:
    """Return the raw findings and updates from one Excel file."""
    workbook = None
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
        return (
            _read_sheet(workbook, FINDINGS_SHEET, FINDING_COLUMNS),
            _read_sheet(workbook, UPDATES_SHEET, UPDATE_COLUMNS),
        )
    except FileError:
        raise
    except Exception as error:
        # A damaged .xlsx can raise many error types. Use one clear error instead.
        raise FileError(
            f"Cannot read {path.name}: {type(error).__name__}: {error}"
        ) from error
    finally:
        if workbook is not None:
            workbook.close()  # Windows keeps the file locked until it is closed


@contextmanager
def safe_replace(path: Path):
    """Write to a temporary file and replace the real file only when complete."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(f".{path.name}.tmp")
    try:
        yield temporary
        try:
            os.replace(temporary, path)
        except PermissionError as error:
            raise FileError(
                f"Cannot replace {path.name}. Close it and run the command again."
            ) from error
    finally:
        temporary.unlink(missing_ok=True)


def write_table(sheet, columns: list[str], rows: list[dict], table_name: str) -> None:
    """Write rows as an Excel table. Text from users never becomes a formula."""
    sheet.append(columns)
    for row_number, row in enumerate(rows, start=2):
        for column_number, column in enumerate(columns, start=1):
            value = row.get(column)
            if isinstance(value, str):
                value = ILLEGAL_CHARACTERS_RE.sub("", value)
            cell = sheet.cell(row_number, column_number, value)
            if cell.data_type == "f":
                cell.data_type = "s"  # text such as "=1+1" must stay text
            if column.endswith("_date"):
                cell.number_format = "yyyy-mm-dd"
            if column in WIDE_COLUMNS:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    for number, column in enumerate(columns, start=1):
        width = WIDE_COLUMNS.get(column, max(14, len(column) + 5))
        sheet.column_dimensions[get_column_letter(number)].width = width
    # An Excel table needs at least one row below its header.
    last_cell = f"{get_column_letter(len(columns))}{max(2, len(rows) + 1)}"
    table = Table(displayName=table_name, ref=f"A1:{last_cell}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)
    sheet.freeze_panes = "A2"


def _add_lists(workbook, catalogs: Catalogs) -> dict[str, str]:
    """Create the Listas sheet and return the cell range of each list."""
    sheet = workbook.create_sheet("Listas")
    lists = [
        ("audit_type", AUDIT_TYPES, None),
        ("area_code", list(catalogs.areas), [a["area_name"] for a in catalogs.areas.values()]),
        ("category_code", list(catalogs.categories),
         [c["category_name"] for c in catalogs.categories.values()]),
        ("priority", PRIORITIES, None),
        ("person_code", list(catalogs.people),
         [p["person_name"] for p in catalogs.people.values()]),
        ("new_status", STATUSES[1:], None),  # the program creates Open
    ]
    ranges, column_number = {}, 1
    for name, values, labels in lists:
        letter = get_column_letter(column_number)
        for offset, values_to_write in enumerate([values, labels] if labels else [values]):
            column = column_number + offset
            header = sheet.cell(1, column, name if offset == 0 else "name")
            header.font = Font(bold=True)
            for row_number, value in enumerate(values_to_write, start=2):
                sheet.cell(row_number, column, value)
            sheet.column_dimensions[get_column_letter(column)].width = 24
        ranges[name] = f"Listas!${letter}$2:${letter}${len(values) + 1}"
        column_number += 2 if labels else 1
    sheet.freeze_panes = "A2"
    return ranges


def _add_list_validation(sheet, columns, column: str, cell_range: str) -> None:
    letter = get_column_letter(columns.index(column) + 1)
    validation = DataValidation(type="list", formula1=f"={cell_range}", allow_blank=True)
    validation.showErrorMessage = True
    validation.errorTitle = "Valor no válido"
    validation.error = "Selecciona una opción de la lista."
    sheet.add_data_validation(validation)
    validation.add(f"{letter}2:{letter}{TEMPLATE_LAST_ROW}")


def _add_date_validation(sheet, columns, column: str) -> None:
    letter = get_column_letter(columns.index(column) + 1)
    validation = DataValidation(
        type="date", operator="greaterThan", formula1="DATE(2020,1,1)", allow_blank=True
    )
    validation.showErrorMessage = True
    validation.errorTitle = "Fecha no válida"
    validation.error = "Escribe una fecha real, posterior al 1 de enero de 2020."
    sheet.add_data_validation(validation)
    validation.add(f"{letter}2:{letter}{TEMPLATE_LAST_ROW}")
    for row_number in range(2, TEMPLATE_LAST_ROW + 1):
        # Year first avoids confusing the day and month.
        sheet[f"{letter}{row_number}"].number_format = "yyyy-mm-dd"


def create_capture_file(
    path: Path, catalogs: Catalogs, findings=(), updates=(), overwrite: bool = False
) -> None:
    """Create the capture workbook, either empty or with demo rows."""
    if path.exists() and not overwrite:
        raise FileError(f"{path.name} already exists and was not replaced.")

    workbook = Workbook()
    help_sheet = workbook.active
    help_sheet.title = "Instrucciones"
    help_sheet.column_dimensions["A"].width = 100
    for row_number, text in enumerate(INSTRUCTIONS, start=1):
        cell = help_sheet.cell(row_number, 1, text)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    help_sheet["A1"].font = Font(bold=True, size=14)

    findings_sheet = workbook.create_sheet(FINDINGS_SHEET)
    write_table(findings_sheet, FINDING_COLUMNS, list(findings), "tblHallazgos")
    updates_sheet = workbook.create_sheet(UPDATES_SHEET)
    write_table(updates_sheet, UPDATE_COLUMNS, list(updates), "tblActualizaciones")

    ranges = _add_lists(workbook, catalogs)
    for column in ("audit_type", "area_code", "category_code", "priority"):
        _add_list_validation(findings_sheet, FINDING_COLUMNS, column, ranges[column])
    _add_list_validation(
        findings_sheet, FINDING_COLUMNS, "owner_code", ranges["person_code"]
    )
    _add_list_validation(updates_sheet, UPDATE_COLUMNS, "new_status", ranges["new_status"])
    _add_list_validation(updates_sheet, UPDATE_COLUMNS, "updated_by", ranges["person_code"])
    for column in ("audit_date", "due_date"):
        _add_date_validation(findings_sheet, FINDING_COLUMNS, column)
    _add_date_validation(updates_sheet, UPDATE_COLUMNS, "event_date")

    with safe_replace(path) as temporary:
        workbook.save(temporary)
