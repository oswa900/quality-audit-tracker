"""Compare KPIs with hand-calculated results and SQL, and check the reports."""

import json
from datetime import date

import pandas as pd
import pytest
from conftest import AS_OF, close_steps, finding, update
from openpyxl import load_workbook

from audit_tracker import database, metrics, reporting
from audit_tracker.cli import main
from audit_tracker.config import INPUT_DIR, PROJECT_ROOT
from audit_tracker.excel_io import read_capture_file

DEMO_FILE = INPUT_DIR / "demo_findings.xlsx"


@pytest.fixture
def demo_conn(conn, catalogs):
    database.import_rows(
        conn, DEMO_FILE.name, "hash", *read_capture_file(DEMO_FILE), catalogs, AS_OF
    )
    return conn


def sql_statements(file_name):
    text = (PROJECT_ROOT / "sql" / file_name).read_text(encoding="utf-8")
    return [statement for statement in text.split(";") if "SELECT" in statement]


# KPIs ----------------------------------------------------------------------------------

def test_on_time_rate_includes_overdue_pending_findings(load, conn):
    """10 due: 6 on time, 2 late, and 2 pending. Two more are not due yet."""
    findings, updates = [], []
    for number in range(12):
        code = f"F{number}"
        due = date(2026, 11, 20) if number < 10 else date(2026, 12, 15)
        findings.append(finding(code, due_date=due))
        if number < 6:
            updates += close_steps(code, day=20, prefix=f"{code}-")  # on the due date
        elif number < 8:
            updates += close_steps(code, day=21, prefix=f"{code}-")  # one day late
    load(findings, updates)

    kpis = metrics.calculate_kpis(metrics.load_findings(conn, AS_OF))
    assert (kpis["due_findings"], kpis["pending"], kpis["overdue"]) == (10, 4, 2)
    assert kpis["on_time_rate"] == pytest.approx(0.60)  # only closed: 6/8 = 75%
    assert kpis["overdue_rate"] == pytest.approx(0.50)
    assert kpis["median_days_to_close"] == 18  # from November 2 to 20
    assert kpis["average_days_to_close"] == pytest.approx(18.25)


def test_finding_due_today_is_due_soon_but_not_overdue(load, conn):
    load([finding()])  # due on November 20
    today = metrics.load_findings(conn, date(2026, 11, 20)).iloc[0]
    tomorrow = metrics.load_findings(conn, date(2026, 11, 21)).iloc[0]
    assert (today["situation"], today["is_due"]) == ("Próximo a vencer", False)
    assert (tomorrow["situation"], tomorrow["days_overdue"]) == ("Vencido", 1)


@pytest.mark.parametrize("day, expected", [(12, "En plazo"), (13, "Próximo a vencer")])
def test_due_soon_means_seven_days(load, conn, day, expected):
    load([finding()])
    result = metrics.load_findings(conn, date(2026, 11, day))
    assert result["situation"].tolist() == [expected]


def test_past_cutoff_ignores_later_events(load, conn):
    load([finding(), finding("F2", audit_code="A2", audit_date=date(2026, 11, 9))],
         close_steps(day=10))
    past = metrics.load_findings(conn, date(2026, 11, 5))
    assert past["finding_code"].tolist() == ["F1"]  # F2 did not exist yet
    assert past["status"].tolist() == ["Pending Verification"]
    assert past["closed_date"].isna().all()
    assert metrics.load_findings(conn, date(2026, 11, 10))["status"].tolist() == [
        "Closed", "Open",
    ]


def test_returned_finding_is_counted_once(load, conn):
    load([finding()], [
        update("U1", 3, "In Progress"), update("U2", 4, "Pending Verification"),
        update("U3", 5, "In Progress", "P09"), update("U4", 6, "Pending Verification"),
        update("U5", 7, "In Progress", "P09"),
    ])
    assert metrics.calculate_kpis(metrics.load_findings(conn, AS_OF))["returned"] == 1
    assert metrics.calculate_kpis(
        metrics.load_findings(conn, date(2026, 11, 4))
    )["returned"] == 0


@pytest.mark.parametrize("days, group", [
    (0, "0-7"), (7, "0-7"), (8, "8-30"), (30, "8-30"),
    (31, "31-60"), (60, "31-60"), (61, "60+"),
])
def test_age_groups(load, conn, days, group):
    audit_date = AS_OF - pd.Timedelta(days=days)
    load([finding(audit_date=audit_date, due_date=AS_OF)])
    counts = metrics.count_by_age(metrics.load_findings(conn, AS_OF))
    assert counts[group] == sum(counts.values()) == 1


def test_backlog_uses_complete_weeks(load, conn):
    """November 8 and 15 are Sundays. The finding is closed on November 15."""
    load([finding()], close_steps(day=15))

    def week_ends(as_of):
        backlog = metrics.build_backlog(metrics.load_findings(conn, as_of), as_of)
        return [value.day for value in backlog["week_end"]]

    assert week_ends(date(2026, 11, 7)) == []  # the first week is not complete
    assert week_ends(date(2026, 11, 8)) == [8]
    assert week_ends(AS_OF) == [8]  # it is not pending on Sunday 15


def test_rates_are_empty_without_data(conn):
    kpis = metrics.calculate_kpis(metrics.load_findings(conn, AS_OF))
    assert kpis["pending"] == 0
    for name in ("overdue_rate", "on_time_rate", "median_days_to_close"):
        assert kpis[name] is None


# pandas compared with SQL ------------------------------------------------------------------

@pytest.mark.parametrize("as_of", [
    date(2026, 5, 1), date(2026, 7, 15), date(2026, 10, 4), AS_OF,
])
def test_pandas_and_sql_give_the_same_kpis(demo_conn, as_of):
    query = sql_statements("kpis.sql")[0]
    sql = dict(demo_conn.execute(query, {"as_of": as_of.isoformat()}).fetchone())
    kpis = metrics.calculate_kpis(metrics.load_findings(demo_conn, as_of))
    for name, value in sql.items():
        assert kpis[name] == pytest.approx(value) if value is not None else (
            kpis[name] is None
        ), name


def test_pandas_and_sql_give_the_same_weekly_backlog(demo_conn):
    query = next(sql for sql in sql_statements("analysis.sql") if "RECURSIVE" in sql)
    expected = [tuple(row) for row in demo_conn.execute(query)]
    findings = metrics.load_findings(demo_conn, AS_OF)
    counts = metrics.build_backlog(findings, AS_OF)["week_end"].value_counts()
    assert [
        (f"{day:%Y-%m-%d}", int(counts.get(day, 0)))
        for day in metrics.list_week_ends(findings, AS_OF)
    ] == expected


def test_all_analysis_queries_return_rows(demo_conn):
    statements = sql_statements("analysis.sql")
    assert len(statements) == 6
    for statement in statements:
        assert demo_conn.execute(statement).fetchall()


def test_demo_story_is_visible(demo_conn):
    df = metrics.load_findings(demo_conn, AS_OF)
    story = df[(df["area_code"] == "MAQ") & (df["category_code"] == "CAL")]
    recent = story["audit_date"] >= "2026-10-01"
    before = metrics.calculate_kpis(story[~recent])["on_time_rate"]
    after = metrics.calculate_kpis(story[recent])["on_time_rate"]
    assert before > 0.5
    assert after == 0


# Reports -------------------------------------------------------------------------------------

def test_excel_report_matches_the_kpis(demo_conn, tmp_path):
    findings = metrics.load_findings(demo_conn, AS_OF)
    kpis = metrics.calculate_kpis(findings)
    path = tmp_path / "report.xlsx"
    reporting.export_audit_report(path, findings, AS_OF)

    workbook = load_workbook(path)
    values = {row[0]: row[1] for row in workbook["Resumen"].iter_rows(values_only=True)}
    assert values["Cumplimiento a tiempo"] == pytest.approx(kpis["on_time_rate"])
    formats = {row[0].value: row[1].number_format for row in workbook["Resumen"].iter_rows()}
    assert formats["Mediana de días para cerrar"] == "0.0"  # "0.#" shows 13 as "13."
    for sheet, name in (("Vencidos", "overdue"), ("ProximosAVencer", "due_soon"),
                        ("Pendientes", "pending"), ("Cerrados", "closed")):
        assert workbook[sheet].max_row - 1 == kpis[name]
    assert len(workbook["Pendientes"].conditional_formatting) > 0
    by_owner = pd.read_excel(path, sheet_name="PorResponsable")
    assert by_owner["pending"].sum() == kpis["pending"]


def test_report_works_without_findings(conn, catalogs, tmp_path):
    findings = metrics.load_findings(conn, AS_OF)
    path = tmp_path / "report.xlsx"
    reporting.export_audit_report(path, findings, AS_OF)
    reporting.export_star_csv(
        tmp_path, reporting.build_star_tables(findings, catalogs, AS_OF)
    )
    reporting.export_expected_kpis(tmp_path / "expected.json", findings, AS_OF)
    values = {row[0]: row[1] for row in load_workbook(path)["Resumen"].iter_rows(values_only=True)}
    assert values["Cumplimiento a tiempo"] == "Sin datos"


def test_user_text_never_becomes_a_formula(load, conn, tmp_path):
    load([finding(description="=HYPERLINK(1)")])
    path = tmp_path / "report.xlsx"
    reporting.export_audit_report(path, metrics.load_findings(conn, AS_OF), AS_OF)
    cells = [cell for row in load_workbook(path)["Pendientes"] for cell in row
             if cell.value == "=HYPERLINK(1)"]
    assert [cell.data_type for cell in cells] == ["s"]


def test_star_schema_keys_are_valid(demo_conn, catalogs):
    findings = metrics.load_findings(demo_conn, AS_OF)
    tables = reporting.build_star_tables(findings, catalogs, AS_OF)
    keys = {"dim_area": "area_code", "dim_category": "category_code",
            "dim_owner": "owner_code", "dim_priority": "priority"}
    for dimension, key in keys.items():
        assert tables[dimension][key].is_unique
        for fact in ("fact_findings", "fact_backlog"):
            assert set(tables[fact][key]) <= set(tables[dimension][key])

    dates = tables["dim_date"]["date"]
    assert dates.is_unique and len(dates) == (dates.max() - dates.min()).days + 1
    for column in ("audit_date", "due_date", "closed_date"):
        assert set(tables["fact_findings"][column].dropna()) <= set(dates)
    assert "email" not in tables["dim_owner"]


def test_report_commands(tmp_path, capsys):
    options = ["--db", str(tmp_path / "demo.db"), "--as-of", AS_OF.isoformat()]
    folder = ["--output-dir", str(tmp_path)]
    assert main(["report", *options, *folder]) == 1
    assert not (tmp_path / "demo.db").exists()  # no empty database was created

    assert main(["import", str(DEMO_FILE), *options, *folder]) == 2
    assert main(["report", *options, *folder]) == 0
    expected = json.loads((tmp_path / "expected_kpis.json").read_text(encoding="utf-8"))
    total = expected["cases"][0]["expected"]
    capsys.readouterr()
    for status in ("pending", "closed", "overdue"):
        assert main(["list", "--status", status, *options]) == 0
        assert capsys.readouterr().out.startswith(f"{total[status]} findings")


def test_expected_values_include_zero_backlog_and_blank_rates(demo_conn, tmp_path):
    path = tmp_path / "expected.json"
    findings = metrics.load_findings(demo_conn, AS_OF)
    reporting.export_expected_kpis(path, findings, AS_OF)
    cases = json.loads(path.read_text(encoding="utf-8"))["cases"]
    assert any(c["expected"]["weekly_backlog"] == 0 and c["expected"]["closed"] > 0
               for c in cases)
    assert any(c["expected"]["total_findings"] == 0
               and c["expected"]["on_time_rate"] is None for c in cases)
