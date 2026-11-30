"""Paths, column names, allowed values, and status rules."""

from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
REFERENCE_DIR = PROJECT_ROOT / "data" / "reference"
INPUT_DIR = PROJECT_ROOT / "data" / "input"
OUTPUT_DIR = PROJECT_ROOT / "data" / "output"
SCHEMA_PATH = PROJECT_ROOT / "sql" / "schema.sql"
DATABASE_PATH = PROJECT_ROOT / "audit_tracker.db"

FINDINGS_SHEET = "Hallazgos"
UPDATES_SHEET = "Actualizaciones"

FINDING_COLUMNS = [
    "finding_code", "audit_code", "audit_type", "audit_date", "area_code",
    "category_code", "description", "priority", "owner_code", "due_date",
]
UPDATE_COLUMNS = [
    "update_code", "finding_code", "event_date", "new_status", "updated_by",
    "comment", "evidence_ref",
]

AUDIT_TYPES = ["PROCESS", "PRODUCT", "SYSTEM", "5S"]
PRIORITIES = ["HIGH", "MEDIUM", "LOW"]

OPEN = "Open"
IN_PROGRESS = "In Progress"
PENDING_VERIFICATION = "Pending Verification"
CLOSED = "Closed"
STATUSES = [OPEN, IN_PROGRESS, PENDING_VERIFICATION, CLOSED]

# Current status -> statuses that can come next. Closed is final.
TRANSITIONS = {
    OPEN: {IN_PROGRESS},
    IN_PROGRESS: {PENDING_VERIFICATION},
    PENDING_VERIFICATION: {CLOSED, IN_PROGRESS},  # effective, or returned
    CLOSED: set(),
}

DUE_SOON_DAYS = 7
