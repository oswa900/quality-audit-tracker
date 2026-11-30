"""Tests for cleaning, the capture template, and the demo data."""

from datetime import date, datetime

import pytest
from openpyxl import load_workbook

from audit_tracker.cleaning import clean_code, clean_date, clean_row, clean_status
from audit_tracker.config import FINDING_COLUMNS, REFERENCE_DIR
from audit_tracker.excel_io import (
    FileError, create_capture_file, load_catalogs, read_capture_file, safe_replace,
)
from scripts.generate_demo_data import generate


@pytest.fixture
def catalogs():
    return load_catalogs(REFERENCE_DIR)


@pytest.mark.parametrize("value, expected", [
    ("2026-10-05", date(2026, 10, 5)),  # must never become May 10
    ("05/10/2026", date(2026, 10, 5)),
    (datetime(2026, 10, 5, 8, 30), date(2026, 10, 5)),
    ("10/25/2026", None),
    ("2026-02-30", None),
    (46300, None),
    (None, None),
])
def test_clean_date(value, expected):
    assert clean_date(value) == expected


def test_clean_codes_and_statuses():
    assert clean_code("  p01 ") == "P01"
    assert clean_code(5.0) == "5"
    assert clean_code("  ") is None
    assert clean_status(" in  PROGRESS ") == "In Progress"
    assert clean_status("Finished") == "Finished"  # the rules will reject it


def test_invalid_dates_are_different_from_empty_dates():
    row = clean_row({"row_number": 2, "audit_date": "bad", "due_date": None})
    assert row["audit_date"] is row["due_date"] is None
    assert row["format_errors"] == ["audit_date"]


def test_template_has_lists_and_is_not_replaced(tmp_path, catalogs):
    path = tmp_path / "template.xlsx"
    create_capture_file(path, catalogs)

    workbook = load_workbook(path)
    for sheet, lists, dates in (("Hallazgos", 5, 2), ("Actualizaciones", 2, 1)):
        types = [rule.type for rule in workbook[sheet].data_validations.dataValidation]
        assert (types.count("list"), types.count("date")) == (lists, dates)
    assert read_capture_file(path) == ([], [])
    with pytest.raises(FileError, match="already exists"):
        create_capture_file(path, catalogs)


def test_reader_keeps_excel_row_numbers_and_formula_text(tmp_path, catalogs):
    path = tmp_path / "file.xlsx"
    create_capture_file(path, catalogs, findings=[
        {"finding_code": "A"}, {}, {"finding_code": "B", "description": "=1+1"},
    ])
    findings, _ = read_capture_file(path)
    assert [(row["row_number"], row["finding_code"]) for row in findings] == [(2, "A"), (4, "B")]
    assert findings[1]["description"] == "=1+1"


def test_wrong_files_have_clear_errors(tmp_path, catalogs):
    damaged = tmp_path / "damaged.xlsx"
    damaged.write_text("not an Excel file")
    with pytest.raises(FileError, match="Cannot read damaged.xlsx"):
        read_capture_file(damaged)

    path = tmp_path / "file.xlsx"
    create_capture_file(path, catalogs)
    workbook = load_workbook(path)
    workbook["Hallazgos"]["A1"] = "wrong"
    workbook.save(path)
    with pytest.raises(FileError, match=FINDING_COLUMNS[0]):
        read_capture_file(path)


def test_catalog_with_repeated_codes_is_rejected(tmp_path):
    for path in REFERENCE_DIR.glob("*.csv"):
        (tmp_path / path.name).write_bytes(path.read_bytes())
    (tmp_path / "areas.csv").write_text("area_code,area_name\nA,One\na,Two\n")
    with pytest.raises(FileError, match="areas.csv"):
        load_catalogs(tmp_path)


def test_failed_write_keeps_the_previous_file(tmp_path):
    path = tmp_path / "report.txt"
    path.write_text("previous")
    with pytest.raises(RuntimeError):
        with safe_replace(path) as temporary:
            temporary.write_text("incomplete")
            raise RuntimeError
    assert path.read_text() == "previous"
    assert list(tmp_path.iterdir()) == [path]


def test_same_seed_creates_the_same_data_and_keeps_existing_files(tmp_path):
    for name in ("a", "b"):
        generate(tmp_path / f"{name}.xlsx", tmp_path / f"{name}.csv", seed=2026)

    assert read_capture_file(tmp_path / "a.xlsx") == read_capture_file(tmp_path / "b.xlsx")
    assert (tmp_path / "a.csv").read_text() == (tmp_path / "b.csv").read_text()
    with pytest.raises(FileError, match="--force"):
        generate(tmp_path / "a.xlsx", tmp_path / "a.csv")
