"""Create Excel reports."""

from pathlib import Path

from openpyxl import Workbook

from audit_tracker.config import (
    FINDING_COLUMNS, FINDINGS_SHEET, UPDATE_COLUMNS, UPDATES_SHEET,
)
from audit_tracker.database import ImportResult
from audit_tracker.excel_io import safe_replace, write_table
from audit_tracker.rules import REJECTED

ISSUE_COLUMNS = ["sheet", "row_number", "record_code", "rule_code", "severity", "detail"]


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
        write_table(
            workbook.create_sheet(sheet_name),
            ["row_number", *columns, "reasons", "detail"], rejected, f"tbl{sheet_name}",
        )

    issues = [
        {"sheet": row.sheet, "row_number": row.raw["row_number"], "record_code": row.code,
         "rule_code": rule, "severity": severity, "detail": detail}
        for row in [*result.findings, *result.updates]
        for rule, severity, detail in row.issues
    ]
    write_table(workbook.create_sheet("Incidencias"), ISSUE_COLUMNS, issues, "tblIncidencias")
    with safe_replace(path) as temporary:
        workbook.save(temporary)
