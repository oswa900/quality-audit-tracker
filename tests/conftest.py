"""Shared helpers for small, readable test data."""

from contextlib import closing
from datetime import date

import pytest

from audit_tracker import database
from audit_tracker.config import REFERENCE_DIR
from audit_tracker.excel_io import load_catalogs

AS_OF = date(2026, 11, 30)


def finding(code="F1", **changes) -> dict:
    """Create a valid finding owned by P01. Use keyword arguments to change it."""
    return {
        "finding_code": code, "audit_code": "A1", "audit_type": "PROCESS",
        "audit_date": date(2026, 11, 2), "area_code": "MAQ", "category_code": "CAL",
        "description": "Test finding", "priority": "HIGH", "owner_code": "P01",
        "due_date": date(2026, 11, 20), **changes,
    }


def update(code, day, status, person="P01", comment="Test", evidence="EV-1", **changes) -> dict:
    """Create an update on one day of November 2026."""
    return {
        "update_code": code, "finding_code": "F1", "event_date": date(2026, 11, day),
        "new_status": status, "updated_by": person, "comment": comment,
        "evidence_ref": evidence, **changes,
    }


def close_steps(finding_code="F1", day=10, prefix="U") -> list[dict]:
    """Create the updates that close a finding. P09 verifies the action."""
    return [
        update(f"{prefix}1", 3, "In Progress", finding_code=finding_code),
        update(f"{prefix}2", 4, "Pending Verification", finding_code=finding_code),
        update(f"{prefix}3", day, "Closed", "P09", finding_code=finding_code),
    ]


@pytest.fixture(scope="session")
def catalogs():
    return load_catalogs(REFERENCE_DIR)


@pytest.fixture
def conn(tmp_path):
    with closing(database.connect(tmp_path / "test.db")) as connection:
        yield connection


@pytest.fixture
def load(conn, catalogs):
    """Return a function that imports rows as if they came from Excel."""
    def _load(findings=(), updates=(), as_of=AS_OF, use_catalogs=catalogs):
        numbered = [
            [{"row_number": number, **row} for number, row in enumerate(rows, start=2)]
            for rows in (findings, updates)
        ]
        return database.import_rows(
            conn, "test.xlsx", "hash", *numbered, use_catalogs, as_of
        )
    return _load
