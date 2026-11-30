"""Read the .eml files again to check them. These tests block network access."""

import csv
import socket
from dataclasses import replace
from datetime import date
from email import policy
from email.parser import BytesParser
from io import BytesIO

import pytest
from conftest import AS_OF, close_steps, finding
from openpyxl import load_workbook

from audit_tracker import database, drafts, metrics
from audit_tracker.cli import main
from audit_tracker.config import INPUT_DIR
from audit_tracker.excel_io import FileError, read_capture_file

DEMO_FILE = INPUT_DIR / "demo_findings.xlsx"


@pytest.fixture(autouse=True)
def block_network(monkeypatch):
    def blocked(*args, **kwargs):
        raise AssertionError("The program tried to use the network")

    monkeypatch.setattr(socket.socket, "connect", blocked)
    monkeypatch.setattr(socket, "create_connection", blocked)
    monkeypatch.setattr(socket, "getaddrinfo", blocked)


@pytest.fixture
def create(conn, catalogs, tmp_path):
    def _create(as_of=AS_OF, use_catalogs=catalogs):
        findings = metrics.load_findings(conn, as_of)
        return drafts.create_drafts(tmp_path, findings, use_catalogs, as_of)
    return _create


def read_email(path):
    return BytesParser(policy=policy.default).parsebytes(path.read_bytes())


def body(message, kind):
    return message.get_body(preferencelist=(kind,)).get_content()


def attached_rows(message):
    attachments = list(message.iter_attachments())
    assert len(attachments) == 1
    workbook = load_workbook(BytesIO(attachments[0].get_content()))
    rows = list(workbook["Hallazgos"].iter_rows(values_only=True))
    return [dict(zip(rows[0], row)) for row in rows[1:]]


def test_each_owner_only_receives_their_urgent_findings(conn, catalogs, create):
    database.import_rows(
        conn, DEMO_FILE.name, "hash", *read_capture_file(DEMO_FILE), catalogs, AS_OF
    )
    folder, index = create()
    df = metrics.load_findings(conn, AS_OF)
    urgent = df[df["is_overdue"] | df["is_due_soon"]]
    owner_rows = [row for row in index if row["owner_code"]]
    assert {row["owner_code"] for row in owner_rows} == set(urgent["owner_code"])

    for row in owner_rows:
        person = catalogs.people[row["owner_code"]]
        expected = urgent[urgent["owner_code"] == row["owner_code"]]
        message = read_email(folder / row["file"])
        rows = attached_rows(message)

        assert message["To"] == person["email"]
        assert message["X-Unsent"] == "1"
        assert {item["finding_code"] for item in rows} == set(expected["finding_code"])
        assert {item["owner_name"] for item in rows} == {person["person_name"]}
        assert f"{row['overdue']} vencidos" in message["Subject"]
        assert AS_OF.isoformat() in message["Subject"]
        for kind in ("plain", "html"):
            text = body(message, kind)
            assert all(code in text for code in expected["finding_code"])
            others = set(urgent["finding_code"]) - set(expected["finding_code"])
            assert not any(code in text for code in others)


def test_quality_summary_has_totals_and_the_full_report(load, create, catalogs):
    load([finding()])
    folder, _ = create()
    message = read_email(folder / "quality_summary.eml")
    quality = [p["email"] for p in catalogs.people.values() if p["role"] == "quality"]
    assert message["To"] == ", ".join(quality)
    assert "1 pendientes y 1 vencidos" in message["Subject"]
    attachment = next(message.iter_attachments())
    assert "Resumen" in load_workbook(BytesIO(attachment.get_content())).sheetnames


def test_index_lists_every_draft(load, create):
    load([finding()])
    folder, index = create()
    with open(folder / "drafts_index.csv", encoding="utf-8-sig") as file:
        saved = list(csv.DictReader(file))
    assert {row["file"] for row in saved} == {path.name for path in folder.glob("*.eml")}
    assert len(saved) == len(index) == 2


def test_user_text_is_escaped_in_html(load, create):
    load([finding(description='<script>alert("x")</script> & more')])
    folder, _ = create()
    html = body(read_email(folder / "owner_P01.eml"), "html")
    assert "<script>" not in html
    assert "&lt;script&gt;" in html and "&amp; more" in html


@pytest.mark.parametrize("address", [
    "", "no-at-sign", "a@example", "=a@example.com",
    "a@example.com\nBcc: b@example.com", "a@example.com\r\nX: 1",
    "a@example.com\n", "a@example.com, b@example.com", "Ana <a@example.com>",
])
def test_invalid_addresses_are_rejected_and_old_drafts_are_kept(
    load, create, catalogs, address
):
    load([finding()])
    folder, _ = create()
    before = (folder / "owner_P01.eml").read_bytes()

    people = {**catalogs.people, "P01": {**catalogs.people["P01"], "email": address}}
    with pytest.raises(FileError, match="Invalid email"):
        create(use_catalogs=replace(catalogs, people=people))
    assert (folder / "owner_P01.eml").read_bytes() == before
    assert list(folder.parent.iterdir()) == [folder]  # no temporary folders remain


def test_closed_finding_is_removed_from_new_drafts(load, create):
    load([finding()])
    folder, _ = create()
    assert (folder / "owner_P01.eml").exists()

    load([], close_steps())
    folder, index = create()
    assert not (folder / "owner_P01.eml").exists()
    assert [row["file"] for row in index] == ["quality_summary.eml"]


def test_finding_that_is_not_urgent_has_no_owner_draft(load, create):
    load([finding(due_date=date(2026, 12, 8))])  # 8 days after the cutoff date
    _, index = create()
    assert [row["owner_code"] for row in index] == [""]


def test_folder_not_created_by_the_program_is_never_replaced(load, create, tmp_path):
    load([finding()])
    folder = tmp_path / "drafts" / AS_OF.isoformat()
    folder.mkdir(parents=True)
    (folder / "important.txt").write_text("keep me")
    with pytest.raises(FileError, match="not created by this program"):
        create()
    assert (folder / "important.txt").read_text() == "keep me"


@pytest.mark.parametrize("failed_rename", [1, 2])
def test_old_drafts_remain_if_the_folder_cannot_be_replaced(
    load, create, monkeypatch, failed_rename
):
    load([finding()])
    folder, _ = create()
    (folder / "old.txt").write_text("previous version")
    calls, original = [], drafts.os.rename

    def rename(source, destination):
        calls.append(source)
        if len(calls) == failed_rename:
            raise PermissionError("file in use")
        original(source, destination)

    monkeypatch.setattr(drafts.os, "rename", rename)
    with pytest.raises(FileError, match="previous drafts were kept"):
        create()
    assert (folder / "old.txt").read_text() == "previous version"
    assert list(folder.parent.iterdir()) == [folder]


def test_drafts_command(tmp_path, capsys):
    options = ["--db", str(tmp_path / "demo.db"), "--as-of", AS_OF.isoformat(),
               "--output-dir", str(tmp_path)]
    assert main(["drafts", *options]) == 1  # nothing has been imported yet
    assert main(["import", str(DEMO_FILE), *options]) == 2
    assert main(["drafts", *options]) == 0
    assert "No email was sent" in capsys.readouterr().out
