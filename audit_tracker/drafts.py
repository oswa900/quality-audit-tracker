"""Create email drafts (.eml files) for a person to review and send.

This module never sends email or connects to a server. It only writes files.
"""

import csv
import os
import re
import shutil
import tempfile
from datetime import date
from email.message import EmailMessage
from email.policy import SMTP
from html import escape
from pathlib import Path

import pandas as pd

from audit_tracker.excel_io import Catalogs, FileError
from audit_tracker.metrics import OVERDUE, calculate_by, calculate_kpis
from audit_tracker.reporting import export_audit_report, export_findings

MARKER = ".created_by_audit_tracker"  # identifies folders this program can replace
EMAIL_PATTERN = re.compile(r"[A-Za-z0-9][A-Za-z0-9._+-]*@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+")
SAFE_CODE_PATTERN = re.compile(r"[A-Z0-9_-]+")
XLSX_TYPE = "vnd.openxmlformats-officedocument.spreadsheetml.sheet"
INDEX_COLUMNS = ["file", "recipients", "owner_code", "overdue", "due_soon"]
NOTE = "Prototipo académico con datos ficticios. Revisa el contenido antes de enviarlo."


def check_email(address: str) -> str:
    """Accept one simple address. Line breaks could add hidden email headers."""
    if not EMAIL_PATTERN.fullmatch(address):
        raise FileError(f"Invalid email address: {address!r}")
    return address


def _html_table(headers: list[str], rows: list[list]) -> str:
    """Build a table. escape() shows user text as text, never as HTML code."""
    def cells(tag, values):
        style = "border:1px solid #bbb;padding:5px;text-align:left"
        return "".join(f'<{tag} style="{style}">{escape(str(v))}</{tag}>' for v in values)

    body = "".join(f"<tr>{cells('td', row)}</tr>" for row in rows)
    return (
        '<table style="border-collapse:collapse">'
        f"<tr>{cells('th', headers)}</tr>{body}</table>"
    )


def _build_message(recipients, subject, greeting, intro, headers, rows, attachment: Path):
    """Create a draft with text and HTML versions and one Excel attachment."""
    message = EmailMessage()
    message["To"] = ", ".join(check_email(address) for address in recipients)
    message["Subject"] = subject
    message["X-Unsent"] = "1"  # asks the email program to open it as a draft

    lines = [" | ".join(str(value) for value in row) for row in [headers, *rows]]
    message.set_content("\n".join([greeting, "", intro, "", *lines, "", NOTE]))
    message.add_alternative(
        '<html><body style="font-family:Arial,sans-serif">'
        f"<p>{escape(greeting)}</p><p>{escape(intro)}</p>"
        f"{_html_table(headers, rows)}<p><em>{escape(NOTE)}</em></p></body></html>",
        subtype="html",
    )
    message.add_attachment(
        attachment.read_bytes(), maintype="application", subtype=XLSX_TYPE,
        filename=attachment.name,
    )
    return message


def _owner_draft(person, findings: pd.DataFrame, as_of: date, folder: Path):
    overdue = int(findings["is_overdue"].sum())
    due_soon = int(findings["is_due_soon"].sum())
    attachment = folder / f"hallazgos_{person['person_code']}.xlsx"
    export_findings(attachment, findings)

    rows = []
    for row in findings.sort_values(["due_date", "finding_code"]).itertuples(index=False):
        situation = row.situation
        if situation == OVERDUE:
            situation += f" ({row.days_overdue} días)"
        rows.append([
            row.finding_code, f"{row.due_date:%Y-%m-%d}", situation, row.status,
            row.description,
        ])
    message = _build_message(
        [person["email"]],
        f"Hallazgos de auditoría: {overdue} vencidos y {due_soon} próximos a vencer"
        f" | Corte {as_of}",
        f"Hola, {person['person_name']}:",
        f"Con corte al {as_of}, tienes {overdue} hallazgos vencidos y {due_soon} próximos "
        "a vencer. Revisa el archivo adjunto y comparte el avance con Calidad.",
        ["Hallazgo", "Compromiso", "Situación", "Estado", "Descripción"],
        rows, attachment,
    )
    return message, overdue, due_soon


def _quality_draft(recipients, findings: pd.DataFrame, as_of: date, folder: Path):
    kpis = calculate_kpis(findings)
    attachment = folder / "audit_report.xlsx"
    export_audit_report(attachment, findings, as_of)

    rate = kpis["on_time_rate"]
    rate_text = "sin datos" if rate is None else f"{rate:.1%}"
    by_area = calculate_by(findings, ["area_name"])
    rows = [
        [row.area_name, row.pending, row.overdue, row.due_soon]
        for row in by_area.itertuples(index=False)
    ]
    message = _build_message(
        recipients,
        f"Resumen de hallazgos: {kpis['pending']} pendientes y {kpis['overdue']} vencidos"
        f" | Corte {as_of}",
        "Hola, equipo de Calidad:",
        f"Con corte al {as_of}, hay {kpis['pending']} hallazgos pendientes: "
        f"{kpis['overdue']} vencidos y {kpis['due_soon']} próximos a vencer. "
        f"El cumplimiento a tiempo es: {rate_text}.",
        ["Área", "Pendientes", "Vencidos", "Próximos a vencer"],
        rows, attachment,
    )
    return message, kpis["overdue"], kpis["due_soon"]


def _write_drafts(folder: Path, findings, catalogs: Catalogs, as_of: date) -> list[dict]:
    """Write all the drafts and their index in a new folder."""
    index = []

    def save(file_name, message, recipients, owner_code, overdue, due_soon):
        (folder / file_name).write_bytes(message.as_bytes(policy=SMTP))
        index.append({
            "file": file_name, "recipients": "; ".join(recipients),
            "owner_code": owner_code, "overdue": overdue, "due_soon": due_soon,
        })

    # Attachments go in a separate temporary folder, so only final files remain.
    with tempfile.TemporaryDirectory() as name:
        attachments = Path(name)
        urgent = findings[findings["is_overdue"] | findings["is_due_soon"]]
        for owner_code, group in urgent.groupby("owner_code"):
            person = catalogs.people.get(owner_code)
            if person is None:
                raise FileError(f"Owner {owner_code} is not in people.csv")
            if not SAFE_CODE_PATTERN.fullmatch(owner_code):
                raise FileError(f"Owner code cannot be used in a file name: {owner_code!r}")
            message, overdue, due_soon = _owner_draft(person, group, as_of, attachments)
            save(f"owner_{owner_code}.eml", message, [person["email"]],
                 owner_code, overdue, due_soon)

        quality = [p["email"] for p in catalogs.people.values() if p["role"] == "quality"]
        if not quality:
            raise FileError("people.csv must include at least one person with role quality")
        message, overdue, due_soon = _quality_draft(quality, findings, as_of, attachments)
        save("quality_summary.eml", message, quality, "", overdue, due_soon)

    with open(folder / "drafts_index.csv", "w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, INDEX_COLUMNS)
        writer.writeheader()
        writer.writerows(index)
    (folder / MARKER).write_text("Generated folder. It can be replaced.\n", encoding="utf-8")
    return index


def _replace_folder(new: Path, target: Path) -> None:
    """Replace the old folder only after all the new files are ready."""
    if not target.exists():
        os.rename(new, target)
        return

    old = new.with_name(new.name + "_old")
    try:
        os.rename(target, old)  # fails if Windows is using the folder or its files
    except OSError as error:
        raise FileError(
            f"Cannot replace {target}. Close its files and run again. "
            "The previous drafts were kept."
        ) from error
    try:
        os.rename(new, target)
    except OSError as error:
        os.rename(old, target)  # restore the previous drafts
        raise FileError(f"Cannot create {target}. The previous drafts were kept.") from error
    try:
        shutil.rmtree(old)
    except OSError as error:
        raise FileError(
            f"The new drafts are ready, but the old folder could not be deleted: {old}"
        ) from error


def create_drafts(
    output_dir: Path, findings: pd.DataFrame, catalogs: Catalogs, as_of: date
) -> tuple[Path, list[dict]]:
    """Create all the drafts for one date. Return their folder and index.

    The complete folder is replaced each time. This removes old drafts for
    people who no longer have urgent findings.
    """
    root = (output_dir / "drafts").resolve()
    target = root / as_of.isoformat()
    # resolve() follows links, so a link cannot make us replace another folder.
    if target.resolve() != target:
        raise FileError(f"{target} is a link, so it was not replaced.")
    if target.exists() and not (target / MARKER).is_file():
        raise FileError(
            f"{target} was not created by this program, so it was not replaced."
        )

    root.mkdir(parents=True, exist_ok=True)
    new = Path(tempfile.mkdtemp(prefix=".new_", dir=root))
    try:
        index = _write_drafts(new, findings, catalogs, as_of)
        _replace_folder(new, target)
    finally:
        # After a successful rename, this temporary folder no longer exists.
        shutil.rmtree(new, ignore_errors=True)
    return target, index
