"""Decide what to do with each imported row. This module never writes data.

Keeping the rules separate from the database makes them easier to test. Every
row gets exactly one result, and every rejected row has at least one reason.
"""

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date

from audit_tracker.cleaning import clean_row
from audit_tracker.config import (
    AUDIT_TYPES, CLOSED, FINDING_COLUMNS, FINDINGS_SHEET, IN_PROGRESS, OPEN,
    PENDING_VERIFICATION, PRIORITIES, STATUSES, TRANSITIONS, UPDATE_COLUMNS,
    UPDATES_SHEET,
)
from audit_tracker.excel_io import Catalogs

INSERTED = "inserted"
ALREADY_LOADED = "already_loaded"
DUPLICATE = "duplicate"
REJECTED = "rejected"
RESULTS = [INSERTED, ALREADY_LOADED, DUPLICATE, REJECTED]

INITIAL_EVENT_PREFIX = "INIT-"  # reserved for the Open event created by the program
AUDIT_FIELDS = ["audit_type", "audit_date", "area_code"]
REQUIRED_UPDATE_COLUMNS = [
    "update_code", "finding_code", "event_date", "new_status", "updated_by",
]


@dataclass
class FindingState:
    """What we need to know about a finding to check its next update."""

    status: str
    last_date: date
    owner_code: str


@dataclass
class SavedData:
    """Data already in the database, using codes as keys."""

    audits: dict[str, tuple] = field(default_factory=dict)
    findings: dict[str, tuple] = field(default_factory=dict)
    updates: dict[str, tuple] = field(default_factory=dict)
    states: dict[str, FindingState] = field(default_factory=dict)


@dataclass
class Row:
    """One Excel row, its original values, its result, and its problems."""

    sheet: str
    code: str | None
    raw: dict
    data: dict
    result: str | None = None
    issues: list[tuple[str, str, str]] = field(default_factory=list)

    def reject(self, rule_code: str, detail: str) -> None:
        self.result = REJECTED
        self.issues.append((rule_code, "error", detail))

    def mark_duplicate(self) -> None:
        self.result = DUPLICATE
        self.issues.append(("DUPLICATE", "info", "Identical row; only one is used"))


def _make_rows(raw_rows, sheet: str, code_column: str) -> list[Row]:
    rows = []
    for raw in raw_rows:
        data = clean_row(raw)
        rows.append(Row(sheet, data[code_column], raw, data))
    return rows


def _content(row: Row, columns: list[str]) -> tuple:
    return tuple(row.data[column] for column in columns)


def _check_repeated_codes(rows, saved_content, columns) -> list[tuple[Row, list[Row]]]:
    """Find saved rows, conflicts, and copies.

    Returns the rows that still need checks. Each one includes its identical
    copies, which will get their result later.
    """
    groups = defaultdict(list)
    pending = []
    for row in rows:
        if row.code is None:
            pending.append((row, []))  # it will be rejected for its missing code
        else:
            groups[row.code].append(row)

    for code, group in groups.items():
        if code in saved_content:
            for row in group:
                if _content(row, columns) == saved_content[code]:
                    row.result = ALREADY_LOADED
                else:
                    row.reject("CONFLICTING_CODE", "This code is saved with different data")
        elif len({_content(row, columns) for row in group}) > 1:
            for row in group:
                row.reject("CONFLICTING_CODE", "This code has different data in the file")
        else:
            pending.append((group[0], group[1:]))
    return pending


def _finish_copies(pending) -> None:
    """Give each copy its result: duplicate, or the same rejection as the first row."""
    for first, copies in pending:
        for copy in copies:
            if first.result == REJECTED:
                copy.result = REJECTED
                copy.issues = list(first.issues)
            else:
                copy.mark_duplicate()


def _check_required(row: Row, columns: list[str]) -> None:
    for column in columns:
        if column in row.data["format_errors"]:
            row.reject("INVALID_FORMAT", f"{column} is not a valid date")
        elif row.data[column] is None:
            row.reject("MISSING_VALUE", f"{column} is empty")


def _check_allowed(row: Row, allowed: dict) -> None:
    for column, values in allowed.items():
        if row.data[column] is not None and row.data[column] not in values:
            row.reject("UNKNOWN_CODE", f"{column} has an unknown value: {row.data[column]}")


def _check_finding(row: Row, catalogs: Catalogs, as_of: date) -> None:
    _check_required(row, FINDING_COLUMNS)
    _check_allowed(row, {
        "audit_type": AUDIT_TYPES,
        "area_code": catalogs.areas,
        "category_code": catalogs.categories,
        "priority": PRIORITIES,
        "owner_code": catalogs.people,
    })
    audit_date, due_date = row.data["audit_date"], row.data["due_date"]
    if audit_date and audit_date > as_of:
        row.reject("FUTURE_DATE", "audit_date is after the cutoff date")
    if audit_date and due_date and due_date < audit_date:
        row.reject("DUE_BEFORE_AUDIT", "due_date is before audit_date")


def _check_audits(rows: list[Row], saved_audits: dict[str, tuple]) -> None:
    """All findings in one audit must have the same type, date, and area."""
    by_audit = defaultdict(list)
    for row in rows:
        by_audit[row.data["audit_code"]].append(row)
    for audit_code, group in by_audit.items():
        if audit_code in saved_audits:
            for row in group:
                if _content(row, AUDIT_FIELDS) != saved_audits[audit_code]:
                    row.reject("AUDIT_CONFLICT", "The saved audit has different data")
        elif len({_content(row, AUDIT_FIELDS) for row in group}) > 1:
            # We cannot know which version is correct, so we reject them all.
            for row in group:
                row.reject("AUDIT_CONFLICT", "This audit has different data in the file")


def evaluate_findings(raw_rows, saved: SavedData, catalogs: Catalogs, as_of: date) -> list[Row]:
    """Give every finding row one result."""
    rows = _make_rows(raw_rows, FINDINGS_SHEET, "finding_code")
    pending = _check_repeated_codes(rows, saved.findings, FINDING_COLUMNS)
    for row, _ in pending:
        _check_finding(row, catalogs, as_of)
    _check_audits([row for row, _ in pending if row.result is None], saved.audits)
    for row, _ in pending:
        row.result = row.result or INSERTED
    _finish_copies(pending)
    return rows


def _check_update(row: Row, catalogs: Catalogs, states, as_of: date) -> None:
    """Check the values of one update, without looking at other updates."""
    _check_required(row, REQUIRED_UPDATE_COLUMNS)
    _check_allowed(row, {"new_status": STATUSES, "updated_by": catalogs.people})
    if row.code and row.code.startswith(INITIAL_EVENT_PREFIX):
        row.reject("INVALID_FORMAT", f"update_code cannot start with {INITIAL_EVENT_PREFIX}")
    if row.data["event_date"] and row.data["event_date"] > as_of:
        row.reject("FUTURE_DATE", "event_date is after the cutoff date")
    if row.data["finding_code"] and row.data["finding_code"] not in states:
        row.reject("FINDING_NOT_AVAILABLE", "The finding does not exist or was rejected")


def check_transition(row: Row, state: FindingState) -> None:
    """Check one update against the finding's current status."""
    data, new_status = row.data, row.data["new_status"]
    if data["event_date"] < state.last_date:
        row.reject("OUT_OF_ORDER", f"event_date is before the last change ({state.last_date})")
    if new_status not in TRANSITIONS[state.status]:
        row.reject("INVALID_TRANSITION", f"{state.status} cannot change to {new_status}")
    if new_status == PENDING_VERIFICATION and not data["evidence_ref"]:
        row.reject("MISSING_EVIDENCE", "Verification requires an evidence reference")

    was_returned = state.status == PENDING_VERIFICATION and new_status == IN_PROGRESS
    if (new_status == CLOSED or was_returned) and not data["comment"]:
        row.reject("MISSING_COMMENT", "Closing or returning a finding requires a comment")
    if (new_status == CLOSED or was_returned) and data["updated_by"] == state.owner_code:
        row.reject("SAME_PERSON", "The owner cannot verify their own action")


def evaluate_updates(
    raw_rows, saved: SavedData, finding_rows: list[Row], catalogs: Catalogs, as_of: date
) -> tuple[list[Row], list[Row]]:
    """Give every update one result.

    Returns all rows in their file order and the accepted rows in the order in
    which they must be saved.
    """
    rows = _make_rows(raw_rows, UPDATES_SHEET, "update_code")
    pending = _check_repeated_codes(rows, saved.updates, UPDATE_COLUMNS)

    # Known findings = saved findings + new findings accepted from this file.
    states = dict(saved.states)
    for finding in finding_rows:
        if finding.result == INSERTED:
            states[finding.code] = FindingState(
                OPEN, finding.data["audit_date"], finding.data["owner_code"]
            )
    for row, _ in pending:
        _check_update(row, catalogs, states, as_of)

    # Apply the updates of each finding in order. Conflicting rows are included
    # because they also stop the updates that come after them.
    copies = {id(copy) for _, group in pending for copy in group}
    by_finding = defaultdict(list)
    for row in rows:
        if row.result != ALREADY_LOADED and id(row) not in copies:
            by_finding[row.data["finding_code"]].append(row)

    accepted = []
    for finding_code, group in by_finding.items():
        # An update without a valid date goes first. We cannot know when it
        # happened, so it stops all the new updates for that finding.
        group.sort(key=lambda row: (row.data["event_date"] or date.min, row.code or ""))
        blocked = False
        for row in group:
            if row.result is None:
                if blocked:
                    row.reject("PREVIOUS_REJECTED", "An earlier update was rejected")
                else:
                    check_transition(row, states[finding_code])
            if row.result == REJECTED:
                blocked = True
                continue
            row.result = INSERTED
            accepted.append(row)
            states[finding_code] = FindingState(
                row.data["new_status"], row.data["event_date"],
                states[finding_code].owner_code,
            )
    _finish_copies(pending)
    return rows, accepted
