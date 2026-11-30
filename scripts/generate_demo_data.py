"""Create a fictional capture workbook with known, documented errors.

Run from the project root:  python -m scripts.generate_demo_data

This script shares the Excel template and catalogs with the application, but not
the cleaning or validation code. The application never reads the error list that
this script creates; only the tests use it.
"""

import argparse
import csv
import random
from datetime import date, timedelta
from pathlib import Path

from audit_tracker.config import INPUT_DIR, REFERENCE_DIR
from audit_tracker.excel_io import Catalogs, FileError, create_capture_file, load_catalogs

AS_OF = date(2026, 11, 30)
FIRST_AUDIT = date(2026, 6, 3)
AUDIT_COUNT = 26  # one audit per week
DAYS_TO_FIX = {"HIGH": 7, "MEDIUM": 15, "LOW": 30}
AUDIT_TYPES = ["PROCESS", "PRODUCT", "SYSTEM", "5S"]

# Planted story: from October, MAQ closes calibration (CAL) findings late.
STORY_AREA, STORY_CATEGORY, STORY_START = "MAQ", "CAL", date(2026, 10, 1)
EXTRA_STORY_AUDIT = 20  # makes MAQ appear often enough after October

DESCRIPTIONS = {
    "CAL": ["Instrumento con calibración vencida", "Etiqueta de calibración ilegible",
            "Equipo sin registro de verificación"],
    "DOC": ["Instrucción de trabajo obsoleta", "Formato sin número de revisión"],
    "TRZ": ["Contenedor sin identificación de lote", "Registro de lote incompleto"],
    "CAP": ["Matriz de capacitación sin actualizar", "Falta evidencia de capacitación"],
    "ORD": ["Área de trabajo sin delimitar", "Herramienta fuera de su lugar"],
    "PRO": ["Parámetro del proceso sin registrar", "Plan de reacción no disponible"],
}


def _add_update(updates, finding, day, status, person, comment=None, evidence=None) -> dict:
    update = {
        "update_code": f"UPD-{len(updates) + 1:04d}",
        "finding_code": finding["finding_code"],
        "event_date": day,
        "new_status": status,
        "updated_by": person,
        "comment": comment,
        "evidence_ref": evidence,
    }
    updates.append(update)
    return update


def _add_history(rng, finding, updates, auditors) -> str:
    """Add the updates that happened by AS_OF and return the final status."""
    start, due = finding["audit_date"], finding["due_date"]
    story = (
        finding["area_code"] == STORY_AREA
        and finding["category_code"] == STORY_CATEGORY
        and start >= STORY_START
    )
    factor = rng.uniform(1.8, 3.0) if story else rng.uniform(0.4, 1.12)
    total_days = max(4, round((due - start).days * factor))
    # Some findings are never started, and others are started but never finished.
    chance = 1.0 if story else rng.random()
    not_started, stalled = chance < 0.07, 0.07 <= chance < 0.11
    returned = rng.random() < 0.12
    owner, auditor = finding["owner_code"], rng.choice(auditors)
    evidence = f"EV-{finding['finding_code'][-4:]}"

    steps = []
    if not not_started:
        steps.append((0.25, "In Progress", owner, "Acción iniciada", None))
    if not not_started and not stalled:
        if returned:
            steps += [
                (0.50, "Pending Verification", owner, "Acción terminada", evidence),
                (0.65, "In Progress", auditor, "La acción no fue efectiva", None),
            ]
        steps += [
            (0.80, "Pending Verification", owner, "Acción terminada", f"{evidence}-F"),
            (1.00, "Closed", auditor, "Se verificó que la acción fue efectiva", None),
        ]

    status = "Open"
    for fraction, new_status, person, comment, reference in steps:
        day = start + timedelta(days=round(total_days * fraction))
        if day > AS_OF:
            break
        _add_update(updates, finding, day, new_status, person, comment, reference)
        status = new_status
    return status


def _make_valid_data(rng, catalogs: Catalogs):
    """Create valid findings and updates, plus the final status of each finding."""
    owners = [code for code, p in catalogs.people.items() if p["role"] == "owner"]
    auditors = [code for code, p in catalogs.people.items() if p["role"] == "quality"]
    area_codes, category_codes = list(catalogs.areas), list(catalogs.categories)
    # Each area has up to two possible owners, so every owner has some work.
    owners_by_area = {
        area: owners[index::len(area_codes)] for index, area in enumerate(area_codes)
    }
    findings, updates, final_status = [], [], {}

    for audit_number in range(AUDIT_COUNT):
        audit_date = FIRST_AUDIT + timedelta(weeks=audit_number)
        area = area_codes[(audit_number + 2) % len(area_codes)]
        if audit_number == EXTRA_STORY_AUDIT:
            area = STORY_AREA
        story_audit = area == STORY_AREA and audit_date >= STORY_START

        for number in range(rng.choice([5, 6, 6, 7])):
            in_story = story_audit and number < 4
            category = STORY_CATEGORY if in_story else rng.choice(category_codes)
            priority = (
                rng.choice(["HIGH", "MEDIUM"]) if in_story
                else rng.choices(["HIGH", "MEDIUM", "LOW"], [2, 5, 3])[0]
            )
            finding = {
                "finding_code": f"FND-{len(findings) + 1:04d}",
                "audit_code": f"AUD-{audit_number + 1:03d}",
                "audit_type": AUDIT_TYPES[audit_number % len(AUDIT_TYPES)],
                "audit_date": audit_date,
                "area_code": area,
                "category_code": category,
                "description": rng.choice(DESCRIPTIONS[category]),
                "priority": priority,
                "owner_code": rng.choice(owners_by_area[area]),
                "due_date": audit_date + timedelta(days=DAYS_TO_FIX[priority]),
            }
            findings.append(finding)
            final_status[finding["finding_code"]] = _add_history(
                rng, finding, updates, auditors
            )
    return findings, updates, final_status, auditors


def _add_errors(findings, updates, final_status, auditors) -> list[dict]:
    """Add bad rows without changing the valid ones. Return the expected problems."""
    expected: list[dict] = []
    by_code = {finding["finding_code"]: finding for finding in findings}
    available = {
        status: [code for code, value in final_status.items() if value == status]
        for status in ("Open", "In Progress", "Pending Verification")
    }

    def expect(sheet, code, rule):
        expected.append({"sheet": sheet, "code": code, "rule_code": rule})

    def take(status) -> dict:
        """Choose a different finding each time, so errors do not affect each other."""
        if not available[status]:
            raise RuntimeError(f"Not enough findings with status {status}; change the seed")
        return by_code[available[status].pop()]

    # Findings ------------------------------------------------------------------
    template, valid_update = dict(findings[-1]), dict(updates[0])
    duplicate_finding = dict(findings[0])
    bad_findings = [
        ("MISSING_VALUE", {"description": None}),
        ("INVALID_FORMAT", {"due_date": "12/31/2026"}),
        ("UNKNOWN_CODE", {"category_code": "XXX"}),
        ("DUE_BEFORE_AUDIT", {"due_date": template["audit_date"] - timedelta(days=1)}),
        ("FUTURE_DATE", {"audit_code": "AUD-901", "audit_date": AS_OF + timedelta(days=1),
                         "due_date": AS_OF + timedelta(days=15)}),
    ]
    for number, (rule, changes) in enumerate(bad_findings, start=1):
        row = {**template, "finding_code": f"FND-9{number:03d}", **changes}
        findings.append(row)
        expect("Hallazgos", row["finding_code"], rule)

    for number, area in enumerate(("ENS", "LOG"), start=1):  # one audit, two areas
        code = f"FND-91{number:02d}"
        findings.append({**template, "finding_code": code, "audit_code": "AUD-902",
                         "area_code": area})
        expect("Hallazgos", code, "AUDIT_CONFLICT")

    for description in ("Primera versión", "Segunda versión"):
        findings.append({**template, "finding_code": "FND-9201", "description": description})
    expect("Hallazgos", "FND-9201", "CONFLICTING_CODE")

    findings.append(duplicate_finding)
    expect("Hallazgos", duplicate_finding["finding_code"], "DUPLICATE")

    # Updates ---------------------------------------------------------------------
    def bad_update(rule, finding, status, person, day=AS_OF, comment="Prueba", evidence=None):
        row = _add_update(updates, finding, day, status, person, comment, evidence)
        expect("Actualizaciones", row["update_code"], rule)
        return row

    finding = take("Open")
    bad_update("MISSING_VALUE", finding, "In Progress", None)
    finding = take("Open")
    bad_update("INVALID_FORMAT", finding, "In Progress", finding["owner_code"], "11/30/2026")
    finding = take("Open")
    bad_update("UNKNOWN_CODE", finding, "In Progress", "P99")
    finding = take("Open")
    bad_update("FUTURE_DATE", finding, "In Progress", finding["owner_code"],
               AS_OF + timedelta(days=1))
    finding = take("Open")
    bad_update("OUT_OF_ORDER", finding, "In Progress", finding["owner_code"],
               finding["audit_date"] - timedelta(days=1))

    finding = take("Open")  # the first update is not allowed, so the second cannot apply
    bad_update("INVALID_TRANSITION", finding, "Closed", auditors[0],
               AS_OF - timedelta(days=1))
    bad_update("PREVIOUS_REJECTED", finding, "In Progress", finding["owner_code"])

    finding = take("Open")
    first = bad_update("CONFLICTING_CODE", finding, "In Progress", finding["owner_code"])
    updates.append({**first, "comment": "Otra versión"})

    finding = take("In Progress")
    bad_update("MISSING_EVIDENCE", finding, "Pending Verification", finding["owner_code"])
    finding = take("Pending Verification")
    bad_update("MISSING_COMMENT", finding, "Closed", auditors[0], comment=None)
    finding = take("Pending Verification")
    bad_update("SAME_PERSON", finding, "Closed", finding["owner_code"])

    missing = {"finding_code": "FND-9999"}
    bad_update("FINDING_NOT_AVAILABLE", missing, "In Progress", "P01")
    rejected = {"finding_code": "FND-9001"}
    bad_update("FINDING_NOT_AVAILABLE", rejected, "In Progress", "P01")

    updates.append(valid_update)
    expect("Actualizaciones", valid_update["update_code"], "DUPLICATE")
    return expected


def _add_harmless_noise(rng, rows, date_column, code_column) -> None:
    """Add formats that the application must clean instead of rejecting."""
    for row in rows:
        roll = rng.random()
        if isinstance(row[date_column], date) and roll < 0.04:
            row[date_column] = row[date_column].strftime("%d/%m/%Y")
        elif isinstance(row[date_column], date) and roll < 0.08:
            row[date_column] = row[date_column].isoformat()
        elif row[code_column] and roll < 0.12:
            row[code_column] = f" {row[code_column].lower()} "


def generate(output: Path, errors_path: Path, seed: int = 2026, force: bool = False):
    """Create the demo files. Return the number of findings, updates, and problems."""
    if not force and (output.exists() or errors_path.exists()):
        raise FileError("Demo files already exist. Use --force to replace them.")
    rng = random.Random(seed)
    catalogs = load_catalogs(REFERENCE_DIR)
    findings, updates, final_status, auditors = _make_valid_data(rng, catalogs)
    expected = _add_errors(findings, updates, final_status, auditors)
    _add_harmless_noise(rng, findings, "audit_date", "owner_code")
    _add_harmless_noise(rng, updates, "event_date", "updated_by")

    create_capture_file(output, catalogs, findings, updates, overwrite=force)
    errors_path.parent.mkdir(parents=True, exist_ok=True)
    with open(errors_path, "w", newline="", encoding="utf-8") as file:
        writer = csv.DictWriter(file, ["sheet", "code", "rule_code"])
        writer.writeheader()
        writer.writerows(expected)
    return len(findings), len(updates), len(expected)


def main() -> None:
    parser = argparse.ArgumentParser(description="Create fictional audit data.")
    parser.add_argument("--output", type=Path, default=INPUT_DIR / "demo_findings.xlsx")
    parser.add_argument(
        "--errors", type=Path, default=REFERENCE_DIR / "injected_errors.csv"
    )
    parser.add_argument("--seed", type=int, default=2026)
    parser.add_argument("--force", action="store_true", help="replace existing files")
    args = parser.parse_args()
    try:
        findings, updates, problems = generate(
            args.output, args.errors, args.seed, args.force
        )
    except (FileError, OSError, RuntimeError) as error:
        parser.exit(1, f"Error: {error}\n")
    print(f"Created {findings} finding rows and {updates} update rows.")
    print(f"Documented problems: {problems}")


if __name__ == "__main__":
    main()
