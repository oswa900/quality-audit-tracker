"""SQLite connection, imports, and data queries.

All values use ? parameters, which prevents SQL injection.
"""

import sqlite3
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from audit_tracker.config import FINDING_COLUMNS, OPEN, SCHEMA_PATH, UPDATE_COLUMNS
from audit_tracker.excel_io import Catalogs
from audit_tracker.rules import (
    INITIAL_EVENT_PREFIX, INSERTED, RESULTS, FindingState, Row, SavedData,
    evaluate_findings, evaluate_updates,
)


@dataclass
class ImportResult:
    import_id: int
    findings: list[Row]
    updates: list[Row]

    def counts(self) -> dict[str, dict[str, int]]:
        """Count the rows that were read and each result."""
        return {
            name: {
                "read": len(rows),
                **{result: sum(row.result == result for row in rows) for result in RESULTS},
            }
            for name, rows in (("findings", self.findings), ("updates", self.updates))
        }


def connect(path: Path) -> sqlite3.Connection:
    """Open the database and create its tables if they do not exist."""
    path.parent.mkdir(parents=True, exist_ok=True)
    # isolation_level=None means that only transaction() starts transactions.
    conn = sqlite3.connect(path, isolation_level=None)
    try:
        conn.row_factory = sqlite3.Row
        # SQLite needs both settings on every new connection. The second one makes
        # INSERT OR REPLACE activate the triggers that protect the history.
        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute("PRAGMA recursive_triggers = ON")
        conn.executescript(SCHEMA_PATH.read_text(encoding="utf-8"))
    except Exception:
        conn.close()
        raise
    return conn


@contextmanager
def transaction(conn: sqlite3.Connection):
    """Save all changes, or cancel all of them if there is an error.

    IMMEDIATE blocks other writers before we read. This way, the saved data
    cannot change between the checks and the inserts.
    """
    conn.execute("BEGIN IMMEDIATE")
    try:
        yield
        conn.execute("COMMIT")
    except BaseException:
        conn.execute("ROLLBACK")
        raise


def _sync_catalogs(conn, catalogs: Catalogs) -> None:
    """Add new codes and update names. Codes are never deleted."""
    conn.executemany(
        """INSERT INTO areas VALUES (:area_code, :area_name)
           ON CONFLICT (area_code) DO UPDATE SET area_name = excluded.area_name""",
        catalogs.areas.values(),
    )
    conn.executemany(
        """INSERT INTO categories VALUES (:category_code, :category_name)
           ON CONFLICT (category_code) DO UPDATE SET category_name = excluded.category_name""",
        catalogs.categories.values(),
    )
    conn.executemany(
        """INSERT INTO people VALUES (:person_code, :person_name, :email, :role)
           ON CONFLICT (person_code) DO UPDATE SET person_name = excluded.person_name,
               email = excluded.email, role = excluded.role""",
        catalogs.people.values(),
    )


def _to_tuple(row: sqlite3.Row, columns: list[str]) -> tuple:
    """Convert a saved row to the same format as a clean Excel row."""
    return tuple(
        date.fromisoformat(row[column]) if column.endswith("_date") else row[column]
        for column in columns
    )


def load_saved_data(conn) -> SavedData:
    """Read what the rules need to compare new rows with saved rows."""
    saved = SavedData()
    for row in conn.execute("SELECT * FROM audits"):
        saved.audits[row["audit_code"]] = _to_tuple(
            row, ["audit_type", "audit_date", "area_code"]
        )
    for row in conn.execute("SELECT * FROM findings JOIN audits USING (audit_code)"):
        saved.findings[row["finding_code"]] = _to_tuple(row, FINDING_COLUMNS)
    owner = FINDING_COLUMNS.index("owner_code")
    # Rows are in order, so the last event of each finding sets its current state.
    for row in conn.execute("SELECT * FROM finding_events ORDER BY event_id"):
        code = row["finding_code"]
        if not row["update_code"].startswith(INITIAL_EVENT_PREFIX):
            saved.updates[row["update_code"]] = _to_tuple(row, UPDATE_COLUMNS)
        saved.states[code] = FindingState(
            row["new_status"], date.fromisoformat(row["event_date"]),
            saved.findings[code][owner],
        )
    return saved


def _to_sql(data: dict) -> dict:
    """Convert dates to ISO text, the format used in the tables."""
    return {
        key: value.isoformat() if isinstance(value, date) else value
        for key, value in data.items() if key != "format_errors"
    }


def _insert_event(conn, event: dict) -> None:
    conn.execute(
        """INSERT INTO finding_events (update_code, finding_code, event_date, new_status,
               updated_by, comment, evidence_ref, import_id)
           VALUES (:update_code, :finding_code, :event_date, :new_status,
               :updated_by, :comment, :evidence_ref, :import_id)""",
        event,
    )


def _insert_import(conn, file_name, sha256, as_of, counts) -> int:
    values = [
        count for name in ("findings", "updates") for count in counts[name].values()
    ]
    cursor = conn.execute(
        """INSERT INTO imports (file_name, sha256, as_of,
               findings_read, findings_inserted, findings_already_loaded,
               findings_duplicate, findings_rejected,
               updates_read, updates_inserted, updates_already_loaded,
               updates_duplicate, updates_rejected)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        [file_name, sha256, as_of.isoformat(), *values],
    )
    return cursor.lastrowid


def import_rows(
    conn, file_name: str, sha256: str, raw_findings: list[dict], raw_updates: list[dict],
    catalogs: Catalogs, as_of: date,
) -> ImportResult:
    """Check and save one file in a single transaction.

    Rejected rows do not stop valid rows. A technical error cancels everything.
    """
    with transaction(conn):
        _sync_catalogs(conn, catalogs)
        saved = load_saved_data(conn)
        findings = evaluate_findings(raw_findings, saved, catalogs, as_of)
        updates, accepted_updates = evaluate_updates(
            raw_updates, saved, findings, catalogs, as_of
        )
        result = ImportResult(0, findings, updates)
        result.import_id = _insert_import(conn, file_name, sha256, as_of, result.counts())

        for row in findings:
            if row.result != INSERTED:
                continue
            data = {**_to_sql(row.data), "import_id": result.import_id}
            if row.data["audit_code"] not in saved.audits:
                conn.execute(
                    """INSERT INTO audits (audit_code, audit_type, audit_date, area_code)
                       VALUES (:audit_code, :audit_type, :audit_date, :area_code)
                       ON CONFLICT (audit_code) DO NOTHING""",  # other rows can share it
                    data,
                )
            conn.execute(
                """INSERT INTO findings (finding_code, audit_code, category_code,
                       description, priority, owner_code, due_date, import_id)
                   VALUES (:finding_code, :audit_code, :category_code, :description,
                       :priority, :owner_code, :due_date, :import_id)""",
                data,
            )
            _insert_event(conn, {
                "update_code": INITIAL_EVENT_PREFIX + row.code,
                "finding_code": row.code,
                "event_date": data["audit_date"],
                "new_status": OPEN,
                "updated_by": None, "comment": None, "evidence_ref": None,
                "import_id": result.import_id,
            })
        for row in accepted_updates:
            _insert_event(conn, {**_to_sql(row.data), "import_id": result.import_id})

        conn.executemany(
            """INSERT INTO import_issues (import_id, sheet, row_number, record_code,
                   rule_code, severity, detail) VALUES (?, ?, ?, ?, ?, ?, ?)""",
            [(result.import_id, row.sheet, row.raw["row_number"], row.code, *issue)
             for row in [*findings, *updates] for issue in row.issues],
        )
    return result
