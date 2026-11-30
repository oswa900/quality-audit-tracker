"""Calculate finding statuses and KPIs for a cutoff date.

Nothing after the cutoff date is used. With the same database and date, the
results are always the same, so we can also calculate past situations.
"""

import sqlite3
from datetime import date

import pandas as pd

from audit_tracker.config import (
    CLOSED, DUE_SOON_DAYS, IN_PROGRESS, PENDING_VERIFICATION,
)

DATE_COLUMNS = ["audit_date", "due_date", "closed_date"]
AGE_GROUPS = ["0-7", "8-30", "31-60", "60+"]
OVERDUE, DUE_SOON, ON_TRACK = "Vencido", "Próximo a vencer", "En plazo"

FINDINGS_QUERY = """
    SELECT f.finding_code, a.audit_code, a.audit_type, a.audit_date,
           a.area_code, r.area_name, f.category_code, c.category_name,
           f.description, f.priority, f.owner_code, p.person_name AS owner_name,
           f.due_date
    FROM findings f
    JOIN audits a USING (audit_code)
    JOIN areas r USING (area_code)
    JOIN categories c USING (category_code)
    JOIN people p ON p.person_code = f.owner_code
    WHERE a.audit_date <= ?
    ORDER BY f.finding_code
"""
EVENTS_QUERY = """
    SELECT finding_code, event_date, new_status
    FROM finding_events
    WHERE event_date <= ?
    ORDER BY event_id
"""


def _query(conn: sqlite3.Connection, sql: str, as_of: date) -> pd.DataFrame:
    cursor = conn.execute(sql, [as_of.isoformat()])
    columns = [column[0] for column in cursor.description]
    return pd.DataFrame([tuple(row) for row in cursor], columns=columns)


def load_findings(conn: sqlite3.Connection, as_of: date) -> pd.DataFrame:
    """Return one row per finding, with its situation on the cutoff date."""
    findings = _query(conn, FINDINGS_QUERY, as_of)
    events = _query(conn, EVENTS_QUERY, as_of)

    # Events are in order, so the last one gives the current status.
    by_finding = events.groupby("finding_code")
    status = by_finding["new_status"].last()
    closed_date = events[events["new_status"] == CLOSED].set_index("finding_code")["event_date"]
    previous = by_finding["new_status"].shift()
    returns = events[
        (previous == PENDING_VERIFICATION) & (events["new_status"] == IN_PROGRESS)
    ]

    findings["status"] = findings["finding_code"].map(status)
    findings["closed_date"] = findings["finding_code"].map(closed_date)
    findings["was_returned"] = findings["finding_code"].isin(returns["finding_code"])
    for column in DATE_COLUMNS:
        findings[column] = pd.to_datetime(findings[column], format="%Y-%m-%d")
    return _add_situation(findings, pd.Timestamp(as_of))


def _add_situation(findings: pd.DataFrame, cutoff: pd.Timestamp) -> pd.DataFrame:
    """Add the columns used by the KPIs, reports, and Power BI."""
    df = findings
    df["is_pending"] = df["status"] != CLOSED
    df["is_due"] = df["due_date"] < cutoff  # a finding due today is not overdue yet
    df["is_overdue"] = df["is_pending"] & df["is_due"]
    df["is_due_soon"] = (
        df["is_pending"] & ~df["is_due"]
        & (df["due_date"] <= cutoff + pd.Timedelta(days=DUE_SOON_DAYS))
    )
    df["closed_on_time"] = df["closed_date"] <= df["due_date"]  # False if not closed

    df["days_to_close"] = (df["closed_date"] - df["audit_date"]).dt.days.astype("Int64")
    days_open = (cutoff - df["audit_date"]).dt.days.astype("Int64")
    df["days_open"] = days_open.where(df["is_pending"])
    days_overdue = (cutoff - df["due_date"]).dt.days.astype("Int64")
    df["days_overdue"] = days_overdue.where(df["is_overdue"])
    df["age_group"] = pd.cut(
        df["days_open"].astype("Float64"), [-1, 7, 30, 60, float("inf")], labels=AGE_GROUPS
    ).astype("str").where(df["is_pending"])

    df["situation"] = ON_TRACK
    df.loc[df["is_due_soon"], "situation"] = DUE_SOON
    df.loc[df["is_overdue"], "situation"] = OVERDUE
    df["situation"] = df["situation"].where(df["is_pending"], "Cerrado")
    return df


def _rate(numerator, denominator) -> float | None:
    """Divide, or return None when there is no data. None is different from 0%."""
    return float(numerator / denominator) if denominator else None


def calculate_kpis(findings: pd.DataFrame) -> dict:
    """Calculate the KPIs for all findings or for a filtered group."""
    pending = int(findings["is_pending"].sum())
    overdue = int(findings["is_overdue"].sum())
    due = findings[findings["is_due"]]
    days = findings["days_to_close"].dropna()
    return {
        "total_findings": len(findings),
        "pending": pending,
        "closed": len(findings) - pending,
        "overdue": overdue,
        "due_soon": int(findings["is_due_soon"].sum()),
        "overdue_rate": _rate(overdue, pending),
        "due_findings": len(due),
        # The denominator includes overdue findings that are still pending. Using
        # only closed findings would hide the most delayed ones.
        "on_time_rate": _rate(due["closed_on_time"].sum(), len(due)),
        "median_days_to_close": float(days.median()) if len(days) else None,
        "average_days_to_close": float(days.mean()) if len(days) else None,
        "returned": int(findings["was_returned"].sum()),
    }


def calculate_by(findings: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    """Calculate the KPIs for each group, such as each owner or area."""
    rows = [
        {**dict(zip(columns, keys)), **calculate_kpis(group)}
        for keys, group in findings.groupby(columns)
    ]
    return pd.DataFrame(rows)


def count_by_age(findings: pd.DataFrame) -> dict[str, int]:
    """Count pending findings by age, including groups with zero findings."""
    counts = findings["age_group"].value_counts()
    return {group: int(counts.get(group, 0)) for group in AGE_GROUPS}


def list_week_ends(findings: pd.DataFrame, as_of: date) -> list[pd.Timestamp]:
    """Return each completed Sunday from the first audit to the cutoff date."""
    if findings.empty:
        return []
    return list(pd.date_range(findings["audit_date"].min(), as_of, freq="W-SUN"))


def build_backlog(findings: pd.DataFrame, as_of: date) -> pd.DataFrame:
    """Return one row for each pending finding at the end of each week.

    Do not add up several weeks: one finding can appear in many of them.
    """
    columns = ["finding_code", "area_code", "category_code", "priority", "owner_code"]
    weeks = []
    for week_end in list_week_ends(findings, as_of):
        # Closed is final, so a finding was pending if it closed after this Sunday.
        was_pending = (findings["audit_date"] <= week_end) & (
            findings["closed_date"].isna() | (findings["closed_date"] > week_end)
        )
        weeks.append(findings.loc[was_pending, columns].assign(week_end=week_end))
    if not weeks:
        return pd.DataFrame(columns=["week_end", *columns])
    return pd.concat(weeks, ignore_index=True)[["week_end", *columns]]
