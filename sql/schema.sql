-- SQLite tables. This script can run more than once.
-- STRICT makes SQLite check column types. Dates are ISO text (yyyy-mm-dd).
-- date(x, '+0 days') recalculates each date, so it rejects impossible dates.
-- Without '+0 days', SQLite 3.43 accepts 2026-02-30.

CREATE TABLE IF NOT EXISTS areas (
    area_code TEXT NOT NULL PRIMARY KEY,
    area_name TEXT NOT NULL
) STRICT;

CREATE TABLE IF NOT EXISTS categories (
    category_code TEXT NOT NULL PRIMARY KEY,
    category_name TEXT NOT NULL
) STRICT;

CREATE TABLE IF NOT EXISTS people (
    person_code TEXT NOT NULL PRIMARY KEY,
    person_name TEXT NOT NULL,
    email       TEXT NOT NULL,
    role        TEXT NOT NULL CHECK (role IN ('owner', 'quality'))
) STRICT;

-- One row per completed import. Each row that was read must have one result.
CREATE TABLE IF NOT EXISTS imports (
    import_id   INTEGER PRIMARY KEY,
    file_name   TEXT NOT NULL,
    sha256      TEXT NOT NULL,
    as_of       TEXT NOT NULL CHECK (as_of IS date(as_of, '+0 days')),
    imported_at TEXT NOT NULL DEFAULT (datetime('now')),  -- UTC
    findings_read           INTEGER NOT NULL,
    findings_inserted       INTEGER NOT NULL,
    findings_already_loaded INTEGER NOT NULL,
    findings_duplicate      INTEGER NOT NULL,
    findings_rejected       INTEGER NOT NULL,
    updates_read            INTEGER NOT NULL,
    updates_inserted        INTEGER NOT NULL,
    updates_already_loaded  INTEGER NOT NULL,
    updates_duplicate       INTEGER NOT NULL,
    updates_rejected        INTEGER NOT NULL,
    CHECK (findings_read = findings_inserted + findings_already_loaded
                         + findings_duplicate + findings_rejected),
    CHECK (updates_read = updates_inserted + updates_already_loaded
                        + updates_duplicate + updates_rejected)
) STRICT;

CREATE TABLE IF NOT EXISTS audits (
    audit_code TEXT NOT NULL PRIMARY KEY,
    audit_type TEXT NOT NULL CHECK (audit_type IN ('PROCESS', 'PRODUCT', 'SYSTEM', '5S')),
    audit_date TEXT NOT NULL CHECK (audit_date IS date(audit_date, '+0 days')),
    area_code  TEXT NOT NULL REFERENCES areas
) STRICT;

-- The area comes from the audit. The current status comes from finding_events.
CREATE TABLE IF NOT EXISTS findings (
    finding_code  TEXT NOT NULL PRIMARY KEY,
    audit_code    TEXT NOT NULL REFERENCES audits,
    category_code TEXT NOT NULL REFERENCES categories,
    description   TEXT NOT NULL,
    priority      TEXT NOT NULL CHECK (priority IN ('HIGH', 'MEDIUM', 'LOW')),
    owner_code    TEXT NOT NULL REFERENCES people,
    due_date      TEXT NOT NULL CHECK (due_date IS date(due_date, '+0 days')),
    import_id     INTEGER NOT NULL REFERENCES imports
) STRICT;

-- Status history. event_id gives the order of events on the same day.
-- The program creates the first event (Open), so it has no person.
CREATE TABLE IF NOT EXISTS finding_events (
    event_id     INTEGER PRIMARY KEY,
    update_code  TEXT NOT NULL UNIQUE,
    finding_code TEXT NOT NULL REFERENCES findings,
    event_date   TEXT NOT NULL CHECK (event_date IS date(event_date, '+0 days')),
    new_status   TEXT NOT NULL CHECK (
        new_status IN ('Open', 'In Progress', 'Pending Verification', 'Closed')
    ),
    updated_by   TEXT REFERENCES people,
    comment      TEXT,
    evidence_ref TEXT,
    import_id    INTEGER NOT NULL REFERENCES imports,
    CHECK (new_status = 'Open' OR updated_by IS NOT NULL),
    CHECK (new_status <> 'Pending Verification' OR evidence_ref IS NOT NULL),
    CHECK (new_status <> 'Closed' OR comment IS NOT NULL)
) STRICT;

CREATE INDEX IF NOT EXISTS idx_events_finding
    ON finding_events (finding_code, event_date, event_id);

CREATE TABLE IF NOT EXISTS import_issues (
    issue_id    INTEGER PRIMARY KEY,
    import_id   INTEGER NOT NULL REFERENCES imports,
    sheet       TEXT NOT NULL,
    row_number  INTEGER NOT NULL,
    record_code TEXT,
    rule_code   TEXT NOT NULL,
    severity    TEXT NOT NULL CHECK (severity IN ('info', 'error')),
    detail      TEXT NOT NULL
) STRICT;

-- These triggers prevent accidental changes. They do not make the file
-- tamper-proof: a person with access to the database file can remove them.
CREATE TRIGGER IF NOT EXISTS events_no_update BEFORE UPDATE ON finding_events
BEGIN SELECT RAISE(ABORT, 'The status history cannot be changed'); END;

CREATE TRIGGER IF NOT EXISTS events_no_delete BEFORE DELETE ON finding_events
BEGIN SELECT RAISE(ABORT, 'The status history cannot be deleted'); END;

CREATE TRIGGER IF NOT EXISTS findings_no_update BEFORE UPDATE ON findings
BEGIN SELECT RAISE(ABORT, 'Saved findings cannot be changed'); END;

CREATE TRIGGER IF NOT EXISTS findings_no_delete BEFORE DELETE ON findings
BEGIN SELECT RAISE(ABORT, 'Saved findings cannot be deleted'); END;
