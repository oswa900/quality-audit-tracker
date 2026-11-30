"""Tests for the rules, the status history, and imports."""

import csv
import shutil
import sqlite3
from datetime import date
from itertools import product

import pytest
from conftest import AS_OF, close_steps, finding, update
from openpyxl import load_workbook

from audit_tracker import database
from audit_tracker.cli import main
from audit_tracker.config import INPUT_DIR, REFERENCE_DIR, STATUSES
from audit_tracker.excel_io import read_capture_file
from audit_tracker.rules import FindingState, Row, check_transition

DEMO_FILE = INPUT_DIR / "demo_findings.xlsx"
ALLOWED = {
    ("Open", "In Progress"),
    ("In Progress", "Pending Verification"),
    ("Pending Verification", "Closed"),
    ("Pending Verification", "In Progress"),
}


def results(rows):
    return [row.result for row in rows]


def rules(rows):
    return {rule for row in rows for rule, _, _ in row.issues}


def count(conn, table):
    return conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]


# Status changes ------------------------------------------------------------------

@pytest.mark.parametrize("current, new", list(product(STATUSES, STATUSES)))
def test_all_16_status_changes(current, new):
    row = Row("Actualizaciones", "U1", {}, update("U1", 10, new, person="P09"))
    check_transition(row, FindingState(current, date(2026, 11, 2), "P01"))
    assert (row.result != "rejected") == ((current, new) in ALLOWED)


def test_returned_finding_can_be_closed_after_a_second_attempt(load):
    result = load([finding()], [
        update("U1", 3, "In Progress"),
        update("U2", 4, "Pending Verification"),
        update("U3", 5, "In Progress", "P09"),
        update("U4", 6, "Pending Verification"),
        update("U5", 6, "Closed", "P09"),  # same day: the code sets the order
    ])
    assert set(results(result.updates)) == {"inserted"}


@pytest.mark.parametrize("last_update, rule", [
    (update("U3", 5, "Closed", "P01"), "SAME_PERSON"),
    (update("U3", 5, "In Progress", "P01"), "SAME_PERSON"),  # returned by the owner
    (update("U3", 5, "Closed", "P09", comment="  "), "MISSING_COMMENT"),
    (update("U3", 5, "In Progress", "P09", comment=None), "MISSING_COMMENT"),
])
def test_verification_rules(load, last_update, rule):
    result = load([finding()], [*close_steps()[:2], last_update])
    assert results(result.updates) == ["inserted", "inserted", "rejected"]
    assert rules(result.updates) == {rule}


def test_verification_requires_evidence(load):
    result = load([finding()], [
        update("U1", 3, "In Progress"), update("U2", 4, "Pending Verification", evidence=None),
    ])
    assert rules(result.updates) == {"MISSING_EVIDENCE"}


# Invalid rows ----------------------------------------------------------------------

@pytest.mark.parametrize("changes, rule", [
    ({"finding_code": None}, "MISSING_VALUE"),
    ({"description": " "}, "MISSING_VALUE"),
    ({"audit_date": "11/25/2026"}, "INVALID_FORMAT"),
    ({"priority": "URGENT"}, "UNKNOWN_CODE"),
    ({"owner_code": "P99"}, "UNKNOWN_CODE"),
    ({"due_date": date(2026, 11, 1)}, "DUE_BEFORE_AUDIT"),
    ({"audit_date": date(2026, 12, 1), "due_date": date(2026, 12, 9)}, "FUTURE_DATE"),
])
def test_invalid_findings(load, changes, rule):
    result = load([finding(**changes)], [update("U1", 3, "In Progress")])
    assert results(result.findings) == ["rejected"]
    assert rules(result.findings) == {rule}
    assert rules(result.updates) == {"FINDING_NOT_AVAILABLE"}


@pytest.mark.parametrize("changes, rule", [
    ({"updated_by": None}, "MISSING_VALUE"),
    ({"update_code": None}, "MISSING_VALUE"),
    ({"update_code": "INIT-F1"}, "INVALID_FORMAT"),
    ({"event_date": "bad"}, "INVALID_FORMAT"),
    ({"new_status": "Done"}, "UNKNOWN_CODE"),
    ({"event_date": date(2026, 12, 1)}, "FUTURE_DATE"),
    ({"event_date": date(2026, 11, 1)}, "OUT_OF_ORDER"),
    ({"finding_code": "F404"}, "FINDING_NOT_AVAILABLE"),
])
def test_invalid_updates(load, changes, rule):
    result = load([finding()], [{**update("U1", 3, "In Progress"), **changes}])
    assert results(result.findings) == ["inserted"]
    assert results(result.updates) == ["rejected"]
    assert rules(result.updates) == {rule}


def test_rejected_update_stops_only_later_updates_of_that_finding(load):
    result = load([finding(), finding("F2")], [
        update("U3", 6, "Pending Verification"),  # rows can be in any order
        update("U1", 3, "In Progress"),
        update("U2", 5, "Closed", "P09"),  # this change is not allowed
        update("V1", 7, "In Progress", finding_code="F2"),
    ])
    assert results(result.updates) == ["rejected", "inserted", "rejected", "inserted"]
    assert rules(result.updates) == {"INVALID_TRANSITION", "PREVIOUS_REJECTED"}


def test_update_without_a_valid_date_stops_the_other_new_updates(load):
    result = load([finding()], [
        update("U1", 3, "In Progress"), update("U2", 4, "In Progress", event_date="bad"),
    ])
    assert results(result.updates) == ["rejected", "rejected"]
    assert "PREVIOUS_REJECTED" in rules(result.updates)


# Duplicates and conflicts --------------------------------------------------------------

def test_identical_rows_are_saved_once(load):
    result = load([finding(), finding()], [update("U1", 3, "In Progress")] * 2)
    assert results(result.findings) == ["inserted", "duplicate"]
    assert results(result.updates) == ["inserted", "duplicate"]


def test_copies_of_a_rejected_row_are_also_rejected(load):
    result = load([finding(priority="BAD")] * 2, [update("U1", 5, "Closed", "P09")] * 2)
    assert results(result.findings) == results(result.updates) == ["rejected"] * 2


def test_different_versions_in_one_file_are_all_rejected(load):
    result = load(
        [finding(), finding("F2"), finding("F2", priority="LOW")],
        [update("U1", 3, "In Progress"), update("U1", 3, "In Progress", comment="Other")],
    )
    assert results(result.findings) == ["inserted", "rejected", "rejected"]
    assert results(result.updates) == ["rejected", "rejected"]
    assert rules([*result.findings, *result.updates]) == {"CONFLICTING_CODE"}


def test_saved_rows_are_never_replaced(load, conn):
    load([finding()], [update("U1", 3, "In Progress")])
    result = load(
        [finding(due_date=date(2026, 12, 31))],
        [update("U1", 3, "In Progress", comment="Changed")],
    )
    assert rules([*result.findings, *result.updates]) == {"CONFLICTING_CODE"}
    assert conn.execute("SELECT due_date FROM findings").fetchone()[0] == "2026-11-20"


def test_audit_conflicts(load):
    both = load([finding("X1", audit_code="A9"),
                 finding("X2", audit_code="A9", area_code="ENS")])
    assert results(both.findings) == ["rejected", "rejected"]

    load([finding("F1")])
    saved = load([finding("F2"), finding("F3", area_code="ENS")])
    assert results(saved.findings) == ["inserted", "rejected"]
    assert rules(saved.findings) == {"AUDIT_CONFLICT"}


def test_invalid_row_does_not_affect_other_findings_in_its_audit(load):
    result = load([finding("F1"), finding("F2", area_code="BAD")])
    assert results(result.findings) == ["inserted", "rejected"]


# Database ----------------------------------------------------------------------------------

def test_later_file_continues_the_saved_history(load):
    load([finding()], close_steps()[:2])
    old_date = load([], [update("U9", 3, "Closed", "P09")])
    assert rules(old_date.updates) == {"OUT_OF_ORDER"}
    assert results(load([], close_steps()).updates) == [
        "already_loaded", "already_loaded", "inserted",
    ]


def test_error_cancels_the_whole_import(load, conn, monkeypatch):
    def fail_on_update(connection, event, original=database._insert_event):
        if event["update_code"] == "U2":
            raise sqlite3.OperationalError("simulated error")
        original(connection, event)

    monkeypatch.setattr(database, "_insert_event", fail_on_update)
    with pytest.raises(sqlite3.OperationalError, match="simulated"):
        load([finding()], close_steps())
    for table in ("imports", "audits", "findings", "finding_events", "people"):
        assert count(conn, table) == 0

    monkeypatch.undo()
    assert set(results(load([finding()], close_steps()).updates)) == {"inserted"}


@pytest.mark.parametrize("statement", [
    "UPDATE finding_events SET new_status = 'Closed', comment = 'x'",
    "DELETE FROM finding_events",
    "INSERT OR REPLACE INTO finding_events SELECT * FROM finding_events",
    "UPDATE findings SET due_date = '2027-01-01'",
    "DELETE FROM findings",
    "UPDATE imports SET findings_read = findings_read + 1",
    "UPDATE audits SET area_code = 'NOPE'",
    "UPDATE audits SET audit_date = '2026-02-30'",
])
def test_database_protects_its_data(load, conn, statement):
    load([finding()], close_steps())
    with pytest.raises(sqlite3.IntegrityError):
        conn.execute(statement)


# Complete demo file ------------------------------------------------------------------------

def test_demo_file_finds_only_the_known_problems(conn, catalogs):
    """Every known problem is found, and no other row has an issue."""
    result = database.import_rows(
        conn, DEMO_FILE.name, "hash", *read_capture_file(DEMO_FILE), catalogs, AS_OF
    )
    with open(REFERENCE_DIR / "injected_errors.csv", encoding="utf-8") as file:
        expected = {(r["sheet"], r["code"], r["rule_code"]) for r in csv.DictReader(file)}
    found = {
        (row.sheet, row.code, rule)
        for row in [*result.findings, *result.updates] for rule, _, _ in row.issues
    }
    assert found == expected
    for row in [*result.findings, *result.updates]:
        assert (row.result == "rejected") == any(i[1] == "error" for i in row.issues)
    for counts in result.counts().values():
        assert counts.pop("read") == sum(counts.values())


def run_import(folder, file=DEMO_FILE):
    return main(["import", str(file), "--db", str(folder / "demo.db"),
                 "--output-dir", str(folder), "--as-of", AS_OF.isoformat()])


def read_rejected(folder):
    workbook = load_workbook(folder / "rejected_rows.xlsx")
    return {sheet.title: list(sheet.iter_rows(values_only=True)) for sheet in workbook
            if sheet.title != "Incidencias"}


def test_importing_the_demo_twice_adds_nothing(tmp_path, capsys):
    assert run_import(tmp_path) == 2
    first_rejected = read_rejected(tmp_path)
    capsys.readouterr()

    assert run_import(tmp_path) == 2
    output = capsys.readouterr().out
    assert output.count("inserted=0") == 2
    assert read_rejected(tmp_path) == first_rejected
    assert len(first_rejected["Hallazgos"]) > 1


def test_command_errors_return_1(tmp_path, capsys):
    assert run_import(tmp_path, tmp_path / "missing.xlsx") == 1
    assert "Error:" in capsys.readouterr().err


def test_new_catalog_code_accepts_a_rejected_finding(load, catalogs, tmp_path):
    from audit_tracker.excel_io import load_catalogs

    rows = [finding(), finding("F2", category_code="NEW")]
    assert results(load(rows).findings) == ["inserted", "rejected"]

    shutil.copytree(REFERENCE_DIR, tmp_path / "reference")
    with open(tmp_path / "reference" / "categories.csv", "a", encoding="utf-8") as file:
        file.write("NEW,New category\n")
    updated = load_catalogs(tmp_path / "reference")
    assert results(load(rows, use_catalogs=updated).findings) == [
        "already_loaded", "inserted",
    ]
