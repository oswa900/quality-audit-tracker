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

from audit_tracker import database, reporting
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
    return parser


def main(arguments: list[str] | None = None) -> int:
    args = build_parser().parse_args(arguments)
    try:
        return args.function(args)
    except (FileError, OSError, sqlite3.Error) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1
