"""Create the Excel reports and the CSV files for Power BI."""

import json
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from audit_tracker.config import (
    FINDING_COLUMNS, FINDINGS_SHEET, PRIORITIES, UPDATE_COLUMNS, UPDATES_SHEET,
)
from audit_tracker.database import ImportResult
from audit_tracker.excel_io import Catalogs, safe_replace, write_table
from audit_tracker.metrics import (
    AGE_GROUPS, DUE_SOON, OVERDUE, build_backlog, calculate_by, calculate_kpis,
    count_by_age, list_week_ends,
)
from audit_tracker.rules import REJECTED

ISSUE_COLUMNS = ["sheet", "row_number", "record_code", "rule_code", "severity", "detail"]

# Columns shown in lists of findings (also used in the email attachments)
PENDING_COLUMNS = [
    "finding_code", "situation", "due_date", "days_overdue", "days_open", "status",
    "priority", "area_name", "category_name", "description", "owner_name",
    "audit_code", "audit_date",
]
CLOSED_COLUMNS = [
    "finding_code", "audit_date", "due_date", "closed_date", "days_to_close",
    "closed_on_time", "was_returned", "priority", "area_name", "category_name",
    "description", "owner_name",
]
GROUP_COLUMNS = [
    "pending", "overdue", "overdue_rate", "due_soon", "due_findings", "on_time_rate",
]

# KPI, label, and definition shown in the report
KPI_DEFINITIONS = [
    ("total_findings", "Hallazgos", "Auditorías realizadas hasta la fecha de corte"),
    ("pending", "Pendientes", "Hallazgos que no están cerrados"),
    ("overdue", "Vencidos", "Pendientes con fecha compromiso anterior a la fecha de corte"),
    ("overdue_rate", "% de pendientes vencidos", "Vencidos / pendientes"),
    ("due_soon", "Próximos a vencer", "Pendientes que vencen entre la fecha de corte "
     "y los 7 días siguientes"),
    ("due_findings", "Hallazgos con plazo cumplido",
     "Cerrados o pendientes con fecha compromiso anterior a la fecha de corte"),
    ("on_time_rate", "Cumplimiento a tiempo",
     "Cerrados a tiempo / hallazgos con plazo cumplido; incluye los pendientes vencidos"),
    ("median_days_to_close", "Mediana de días para cerrar",
     "Solo cerrados; revísala junto con la antigüedad de los pendientes"),
    ("average_days_to_close", "Promedio de días para cerrar",
     "Solo cerrados; revísalo junto con la antigüedad de los pendientes"),
    ("returned", "Hallazgos devueltos",
     "La acción se devolvió al menos una vez durante la verificación"),
]

FACT_COLUMNS = [
    "finding_code", "audit_code", "audit_type", "audit_date", "due_date", "closed_date",
    "area_code", "category_code", "priority", "owner_code", "description", "status",
    "situation", "age_group", "days_open", "days_overdue", "days_to_close",
    "is_pending", "is_due", "is_overdue", "is_due_soon", "closed_on_time", "was_returned",
]


def _records(frame: pd.DataFrame, columns: list[str]) -> list[dict]:
    """Convert a DataFrame to rows with basic Python types (empty values are None)."""
    def convert(value):
        if value is None or pd.isna(value):
            return None
        if isinstance(value, pd.Timestamp):
            return value.date()
        if hasattr(value, "item"):  # NumPy number or boolean
            value = value.item()
        return {True: "Sí", False: "No"}[value] if isinstance(value, bool) else value

    return [
        {column: convert(value) for column, value in zip(columns, row)}
        for row in frame[columns].itertuples(index=False, name=None)
    ]


def _add_sheet(workbook, title: str, columns: list[str], rows: list[dict]):
    """Add a table. Color helps find urgent rows; the text also shows their situation."""
    sheet = workbook.create_sheet(title)
    write_table(sheet, columns, rows, f"tbl{title}")
    for number, column in enumerate(columns, start=1):
        if column.endswith("_rate"):
            for row_number in range(2, len(rows) + 2):
                sheet.cell(row_number, number).number_format = "0.0%"
    if "situation" in columns and rows:
        letter = get_column_letter(columns.index("situation") + 1)
        cells = f"A2:{get_column_letter(len(columns))}{len(rows) + 1}"
        for text, color in ((OVERDUE, "F8D7C4"), (DUE_SOON, "FFF2CC")):
            fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            sheet.conditional_formatting.add(
                cells, FormulaRule(formula=[f'${letter}2="{text}"'], fill=fill)
            )
    return sheet


def _save(workbook, path: Path) -> None:
    with safe_replace(path) as temporary:
        workbook.save(temporary)


def export_rejected_rows(path: Path, result: ImportResult) -> None:
    """Write rejected rows with their original values and reasons."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet_name, columns, rows in (
        (FINDINGS_SHEET, FINDING_COLUMNS, result.findings),
        (UPDATES_SHEET, UPDATE_COLUMNS, result.updates),
    ):
        rejected = [
            {
                **row.raw,
                "reasons": ", ".join(dict.fromkeys(rule for rule, _, _ in row.issues)),
                "detail": "; ".join(detail for _, _, detail in row.issues),
            }
            for row in rows if row.result == REJECTED
        ]
        _add_sheet(workbook, sheet_name, ["row_number", *columns, "reasons", "detail"],
                   rejected)

    issues = [
        {"sheet": row.sheet, "row_number": row.raw["row_number"], "record_code": row.code,
         "rule_code": rule, "severity": severity, "detail": detail}
        for row in [*result.findings, *result.updates]
        for rule, severity, detail in row.issues
    ]
    _add_sheet(workbook, "Incidencias", ISSUE_COLUMNS, issues)
    _save(workbook, path)


def _add_summary(workbook, findings: pd.DataFrame, as_of: date) -> None:
    sheet = workbook.create_sheet("Resumen")
    sheet["A1"] = "Seguimiento de hallazgos de auditoría"
    sheet["A1"].font = Font(bold=True, size=14)
    sheet["A2"] = f"Fecha de corte: {as_of.isoformat()} | Datos ficticios"

    kpis = calculate_kpis(findings)
    rows = [(label, kpis[name], definition, name) for name, label, definition in KPI_DEFINITIONS]
    rows += [
        (f"Pendientes de {group} días", total, "Días desde la auditoría", "age")
        for group, total in count_by_age(findings).items()
    ]
    for number, title in enumerate(("Indicador", "Valor", "Definición"), start=1):
        sheet.cell(4, number, title).font = Font(bold=True)
    for row_number, (label, value, definition, name) in enumerate(rows, start=5):
        sheet.cell(row_number, 1, label)
        cell = sheet.cell(row_number, 2, "Sin datos" if value is None else value)
        cell.number_format = "0.0%" if name.endswith("_rate") else "0.#" if "days" in name else "0"
        cell.alignment = Alignment(horizontal="right")
        sheet.cell(row_number, 3, definition).alignment = Alignment(wrap_text=True)
    for letter, width in (("A", 34), ("B", 14), ("C", 75)):
        sheet.column_dimensions[letter].width = width


def export_audit_report(path: Path, findings: pd.DataFrame, as_of: date) -> None:
    """Create the follow-up workbook, with the most urgent findings first."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    _add_summary(workbook, findings, as_of)

    pending = findings[findings["is_pending"]].sort_values(["due_date", "finding_code"])
    for title, rows in (
        ("Vencidos", pending[pending["is_overdue"]]),
        ("ProximosAVencer", pending[pending["is_due_soon"]]),
        ("Pendientes", pending),
    ):
        _add_sheet(workbook, title, PENDING_COLUMNS, _records(rows, PENDING_COLUMNS))

    closed = findings[~findings["is_pending"]].sort_values("closed_date", ascending=False)
    _add_sheet(workbook, "Cerrados", CLOSED_COLUMNS, _records(closed, CLOSED_COLUMNS))

    for title, column in (("PorResponsable", "owner_name"), ("PorArea", "area_name")):
        columns = [column, *GROUP_COLUMNS]
        summary = calculate_by(findings, [column])
        rows = _records(summary, columns) if not summary.empty else []
        _add_sheet(workbook, title, columns, rows)
    _save(workbook, path)


def export_findings(path: Path, findings: pd.DataFrame) -> None:
    """Create a small workbook with a list of findings (an email attachment)."""
    workbook = Workbook()
    workbook.remove(workbook.active)
    ordered = findings.sort_values(["due_date", "finding_code"])
    _add_sheet(workbook, "Hallazgos", PENDING_COLUMNS, _records(ordered, PENDING_COLUMNS))
    _save(workbook, path)


def build_star_tables(
    findings: pd.DataFrame, catalogs: Catalogs, as_of: date
) -> dict[str, pd.DataFrame]:
    """Create the Power BI star schema."""
    facts = findings[FACT_COLUMNS].copy()
    flags = facts.select_dtypes("bool").columns
    facts[flags] = facts[flags].astype("int64")  # DAX can add up 0/1 columns

    # One row per day, with no gaps, for every year that appears in the data.
    all_dates = [pd.Timestamp(as_of)]
    for column in ("audit_date", "due_date", "closed_date"):
        all_dates += facts[column].dropna().tolist()
    dates = pd.date_range(f"{min(all_dates).year}-01-01", f"{max(all_dates).year}-12-31")
    week_ends = list_week_ends(findings, as_of)
    owner_codes = set(findings["owner_code"])
    owners = [p for code, p in catalogs.people.items() if code in owner_codes]

    return {
        "dim_date": pd.DataFrame({
            "date": dates,
            "month": dates.strftime("%Y-%m"),
            # Includes Sundays with zero pending findings, so the chart can show them.
            "is_snapshot": dates.isin(week_ends).astype("int64"),
        }),
        "dim_area": pd.DataFrame(catalogs.areas.values()),
        "dim_category": pd.DataFrame(catalogs.categories.values()),
        # Email addresses are not needed in the dashboard, so they are not exported.
        "dim_owner": pd.DataFrame(
            [(p["person_code"], p["person_name"]) for p in owners],
            columns=["owner_code", "owner_name"],
        ),
        "dim_priority": pd.DataFrame({
            "priority": PRIORITIES,
            "priority_name": ["Alta", "Media", "Baja"],
            "priority_order": [1, 2, 3],
        }),
        "dim_age_group": pd.DataFrame({
            "age_group": AGE_GROUPS,
            "age_order": range(1, len(AGE_GROUPS) + 1),
        }),
        "fact_findings": facts,
        "fact_backlog": build_backlog(findings, as_of),
        "report_info": pd.DataFrame({"as_of": [pd.Timestamp(as_of)]}),
    }


def export_star_csv(folder: Path, tables: dict[str, pd.DataFrame]) -> None:
    """Write one CSV per table. Dates use ISO format (yyyy-mm-dd)."""
    for name, table in tables.items():
        with safe_replace(folder / f"{name}.csv") as temporary:
            table.to_csv(temporary, index=False, encoding="utf-8", date_format="%Y-%m-%d")


def export_expected_kpis(path: Path, findings: pd.DataFrame, as_of: date) -> None:
    """Save Python KPI values, with and without filters, to compare with DAX."""
    week_ends = list_week_ends(findings, as_of)
    backlog = build_backlog(findings, as_of)
    filters = [
        {}, {"area_code": "MAQ"}, {"priority": "HIGH"},
        {"area_code": "MAQ", "category_code": "CAL"},
    ]
    # Add a real area and owner combination with pending findings, if there is one.
    pending = findings[findings["is_pending"]]
    if not pending.empty:
        first = pending.sort_values("finding_code").iloc[0]
        filters.append({"area_code": first["area_code"], "owner_code": first["owner_code"]})
    # Add a group with past pending findings but none on the last Sunday. Its
    # result must be zero, not the value of an earlier week.
    keys = ["area_code", "category_code", "owner_code"]
    if week_ends:
        groups = backlog.groupby(keys)["week_end"].max()
        finished = groups[groups < week_ends[-1]]
        if not finished.empty:
            filters.append(dict(zip(keys, finished.index[0])))
    # A combination that does not exist must give blank rates, not 0%.
    used = set(zip(findings["area_code"], findings["owner_code"]))
    unused = [(area, owner) for area in sorted(set(findings["area_code"]))
              for owner in sorted(set(findings["owner_code"])) if (area, owner) not in used]
    if unused:
        filters.append(dict(zip(["area_code", "owner_code"], unused[0])))

    cases = []
    for case in filters:
        selected, selected_backlog = findings, backlog
        for column, value in case.items():
            selected = selected[selected[column] == value]
            selected_backlog = selected_backlog[selected_backlog[column] == value]
        values = calculate_kpis(selected)
        values["weekly_backlog"] = (
            int((selected_backlog["week_end"] == week_ends[-1]).sum()) if week_ends else None
        )
        cases.append({"filters": case, "expected": values})
    content = {"as_of": as_of.isoformat(), "cases": cases}
    with safe_replace(path) as temporary:
        temporary.write_text(json.dumps(content, indent=2), encoding="utf-8")
