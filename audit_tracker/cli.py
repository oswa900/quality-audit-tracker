"""Command-line interface. Run: python -m audit_tracker --help

Exit codes: 0 = success, 1 = technical error, 2 = import with rejected rows.
"""

import argparse
import hashlib
import sqlite3
import sys
from contextlib import closing
from datetime import date
from pathlib import Path

from audit_tracker import database, drafts, metrics, reporting
from audit_tracker.config import DATABASE_PATH, OUTPUT_DIR, REFERENCE_DIR
from audit_tracker.excel_io import (
    FileError, create_capture_file, load_catalogs, read_capture_file,
)


def _iso_date(text: str) -> date:
    try:
        return date.fromisoformat(text)
    except ValueError as error:
        raise argparse.ArgumentTypeError("use the format YYYY-MM-DD") from error


def run_template(args) -> int:
    path = args.output_dir / "capture_template.xlsx"
    create_capture_file(path, load_catalogs(args.reference_dir))
    print(f"Template created: {path}")
    return 0


def run_import(args) -> int:
    catalogs = load_catalogs(args.reference_dir)
    findings, updates = read_capture_file(args.file)
    sha256 = hashlib.sha256(args.file.read_bytes()).hexdigest()
    with closing(database.connect(args.db)) as conn:
        result = database.import_rows(
            conn, args.file.name, sha256, findings, updates, catalogs, args.as_of
        )

    counts = result.counts()
    for name, values in counts.items():
        details = ", ".join(f"{key}={value}" for key, value in values.items())
        print(f"{name.capitalize()}: {details}")

    path = args.output_dir / "rejected_rows.xlsx"
    try:
        reporting.export_rejected_rows(path, result)
    except (FileError, OSError) as error:
        raise FileError(
            f"The valid rows were saved, but the rejection report was not: {error} "
            "Importing the same file again will create it without duplicating data."
        ) from error
    rejected = sum(values["rejected"] for values in counts.values())
    if rejected:
        print(f"{rejected} rows were rejected. Review: {path}")
    return 2 if rejected else 0


def _load_findings(args):
    """Read the findings. Do not create an empty database by mistake."""
    if not args.db.exists():
        raise FileError(f"The database does not exist: {args.db}. Import a file first.")
    with closing(database.connect(args.db)) as conn:
        return metrics.load_findings(conn, args.as_of)


def run_list(args) -> int:
    findings = _load_findings(args)
    filters = {
        "pending": findings["is_pending"],
        "closed": ~findings["is_pending"],
        "overdue": findings["is_overdue"],
    }
    selected = findings[filters[args.status]].sort_values(["due_date", "finding_code"])
    print(f"{len(selected)} findings ({args.status}) on {args.as_of}")
    for row in selected.itertuples(index=False):
        print(f"{row.finding_code:<10} {row.due_date:%Y-%m-%d}  {row.status:<21}"
              f"{row.priority:<7} {row.owner_name:<14} {row.description}")
    return 0


def run_report(args) -> int:
    catalogs = load_catalogs(args.reference_dir)
    findings = _load_findings(args)
    report = args.output_dir / "audit_report.xlsx"
    reporting.export_audit_report(report, findings, args.as_of)
    tables = reporting.build_star_tables(findings, catalogs, args.as_of)
    reporting.export_star_csv(args.output_dir / "powerbi", tables)
    reporting.export_expected_kpis(
        args.output_dir / "expected_kpis.json", findings, args.as_of
    )
    kpis = metrics.calculate_kpis(findings)
    print(f"Cutoff date: {args.as_of} | pending={kpis['pending']} | overdue={kpis['overdue']}")
    print(f"Report: {report}")
    return 0


def run_drafts(args) -> int:
    catalogs = load_catalogs(args.reference_dir)
    findings = _load_findings(args)
    folder, index = drafts.create_drafts(args.output_dir, findings, catalogs, args.as_of)
    print(f"{len(index)} drafts created: {folder}")
    print("No email was sent. Review drafts_index.csv and each draft before sending it.")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="audit_tracker", description="Track quality audit findings (academic prototype)."
    )
    commands = parser.add_subparsers(dest="command", required=True)

    # Options shared by several commands
    folders = argparse.ArgumentParser(add_help=False)
    folders.add_argument("--reference-dir", type=Path, default=REFERENCE_DIR)
    folders.add_argument("--output-dir", type=Path, default=OUTPUT_DIR)
    data = argparse.ArgumentParser(add_help=False)
    data.add_argument("--db", type=Path, default=DATABASE_PATH)
    data.add_argument("--as-of", type=_iso_date, default=date.today(),
                      help="cutoff date, YYYY-MM-DD (default: today)")

    template = commands.add_parser("template", parents=[folders],
                                   help="create an empty capture file")
    template.set_defaults(function=run_template)

    import_command = commands.add_parser("import", parents=[folders, data],
                                         help="check and import a capture file")
    import_command.add_argument("file", type=Path)
    import_command.set_defaults(function=run_import)

    list_command = commands.add_parser("list", parents=[data], help="show findings")
    list_command.add_argument("--status", choices=["pending", "closed", "overdue"],
                              default="pending")
    list_command.set_defaults(function=run_list)

    report = commands.add_parser("report", parents=[folders, data],
                                 help="create the Excel report and Power BI files")
    report.set_defaults(function=run_report)

    drafts_command = commands.add_parser("drafts", parents=[folders, data],
                                         help="create email drafts (nothing is sent)")
    drafts_command.set_defaults(function=run_drafts)
    return parser


def main(arguments: list[str] | None = None) -> int:
    args = build_parser().parse_args(arguments)
    try:
        return args.function(args)
    except (FileError, OSError, sqlite3.Error) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1
