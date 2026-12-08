# Quality Audit Tracker

[![CI](https://github.com/oswa900/quality-audit-tracker/actions/workflows/ci.yml/badge.svg)](https://github.com/oswa900/quality-audit-tracker/actions/workflows/ci.yml)

A tool that follows quality audit findings from registration to verified closure.
It imports data from Excel, checks it with Python, keeps the status history in
SQLite, and creates Excel reports, Power BI data, and email drafts.

> **Academic prototype.** The plant, people, and data are fictional. This project
> is not affiliated with or endorsed by any company, and it does not show
> compliance with any quality standard.

## Business problem

When audit findings are tracked in separate spreadsheets, it is hard to answer:

- Which findings are overdue, and who needs support?
- Was each action checked by someone other than its owner?
- What was the situation on a past date?
- Are delayed findings missing from the results?

## Solution

```mermaid
flowchart LR
    A[Excel capture file] --> B[Python<br/>clean and check]
    B -- Valid --> C[(SQLite<br/>data and history)]
    B -- Rejected --> D[Excel file<br/>with reasons]
    C --> E[KPIs on a<br/>cutoff date]
    E --> F[Excel report]
    E --> G[CSV files for<br/>Power BI]
    E --> H[Email drafts]
    H --> I[A person reviews<br/>and sends them]
```

Each finding follows this process:

```mermaid
stateDiagram-v2
    direction LR
    state "In Progress" as Working
    state "Pending Verification" as Verify
    [*] --> Open
    Open --> Working
    Working --> Verify: evidence required
    Verify --> Closed: another person verifies it
    Verify --> Working: action was not effective
    Closed --> [*]
```

- **Every row has one result.** Rows read = inserted + already loaded + duplicate +
  rejected. Python calculates the counts, and SQLite checks the totals.
- **Saved findings and updates are never replaced.** Importing the same file again
  adds nothing. A saved code with different data is rejected.
- **Each import is all or nothing.** Rejected rows do not stop valid rows, but a
  technical error cancels the whole import.
- **Past results can be calculated again.** The status comes from the event
  history, so reports can use any cutoff date.
- **Emails are never sent automatically.** Each owner's attachment contains only
  their own urgent findings.

## Results with the demo data

Cutoff date: **November 30, 2026**

| Check | Result |
|---|---|
| Imported data | 159 findings and 433 updates |
| Known problems | All 23 rejected rows and 2 duplicates were detected, with no other issues |
| Second import | 0 new rows and the same rejected rows |
| Findings | 128 closed and 31 pending; 22 of the pending findings are overdue |
| On-time rate | **69.0%** (100 of 145 due findings) |
| pandas and SQL | Same shared KPIs on 4 dates and same weekly backlog |
| Email drafts | 8 for owners and 1 summary for Quality |

**Why 69.0% and not 81.3%?** The lower rate includes overdue findings that are
still pending. Using only closed findings gives 81.3%, but hides the longest delays.

The demo data includes late calibration findings in Machining on purpose. Since
October, 0 of the 14 due findings were closed on time, compared with 3 of 3 before.
This sample is too small to show a trend, and it does not explain the cause.

## Project status

| Component | Status |
|---|---|
| Import, rules, history, KPIs, and reports | Working; 121 automated tests pass |
| Excel template and report | Lists, filters, and colors checked in Excel |
| Email drafts | Files checked automatically; not yet opened in Outlook |
| Power BI model | Structure validated with Power BI libraries; not yet opened in Power BI Desktop |
| DAX measures | Written, but not yet tested |
| Power BI dashboard | Not built yet; the two report pages are empty |

## Technologies

| Technology | Purpose |
|---|---|
| Excel and openpyxl | Data entry, drop-down lists, and reports |
| Python and pandas | Checks, KPIs, and data export |
| SQLite and SQL | Relationships, transactions, and status history |
| Power BI and DAX | Star schema and dashboard (in progress) |
| PowerShell | Compare DAX results with Python |
| pytest | Automated tests |

## Getting started

You need Windows and Python 3.11. Run these commands in PowerShell:

```powershell
git clone https://github.com/oswa900/quality-audit-tracker.git
cd quality-audit-tracker
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
```

### Run the demo

```powershell
.\.venv\Scripts\python.exe -m audit_tracker import data\input\demo_findings.xlsx --as-of 2026-11-30
.\.venv\Scripts\python.exe -m audit_tracker report --as-of 2026-11-30
.\.venv\Scripts\python.exe -m audit_tracker drafts --as-of 2026-11-30
.\.venv\Scripts\python.exe -m audit_tracker list --status overdue --as-of 2026-11-30
```

The first command returns exit code **2** because the demo contains errors on
purpose. To see the code, run `$LASTEXITCODE` right after the command.

| Command | Purpose |
|---|---|
| `template` | Create an empty capture file without replacing an existing one |
| `import FILE` | Check and import an Excel file |
| `list --status pending` | Show findings; you can also use `closed` or `overdue` |
| `report` | Create the Excel report and Power BI files |
| `drafts` | Create email drafts; nothing is sent |

All commands except `template` accept `--as-of YYYY-MM-DD`. The default is today.

| Exit code | Meaning |
|---:|---|
| 0 | Completed |
| 1 | Technical error |
| 2 | Import completed, but some rows were rejected (or the command is not valid) |

### Output files

| File in `data/output/` | Content |
|---|---|
| `rejected_rows.xlsx` | Rejected rows, original values, and reasons |
| `audit_report.xlsx` | KPIs and lists of findings |
| `powerbi/*.csv` | Power BI tables |
| `expected_kpis.json` | Python results used to check DAX |
| `drafts/<date>/` | Email drafts and their index |

To build the dashboard, follow the
[Power BI guide (Spanish)](powerbi/GUIA_DASHBOARD.md).

### Run the tests

```powershell
.\.venv\Scripts\python.exe -m pytest
```

The tests use temporary files and databases. The email draft tests also block
network access.

## KPI definitions

| KPI | Definition |
|---|---|
| Pending | Findings that are not closed |
| Overdue | Pending findings with a due date before the cutoff date |
| Overdue rate | Overdue findings / pending findings |
| **On-time rate** | Findings closed on time / **all** findings with a due date before the cutoff date |
| Days to close | Median and average for closed findings, shown with the age of pending findings |
| Weekly backlog | Findings still pending at the end of each completed Sunday |

A finding due today is not overdue yet. Rates without data are blank, not 0%. Do
not add up weekly backlog values: one finding can appear in several weeks. More
findings do not always mean worse quality, because more audits can find more issues.

## Project structure

```text
audit_tracker/  Python application
data/           Fictional catalogs, demo file, and generated output
docs/           Technical documentation (in Spanish)
powerbi/        Power BI project and build guide
scripts/        Demo data generator and DAX check
sql/            Database schema, KPI query, and analysis queries
tests/          Automated tests
```

## Known limitations

- This is a local tool with no login. `updated_by` does not prove who made a change.
- The triggers prevent accidental changes to saved findings and their history.
  Someone with access to the database file can still remove the triggers.
- Python checks the order of status changes. A manual database insert could skip
  those checks.
- `evidence_ref` stores only a reference. The program does not check that the
  evidence exists.
- Due dates cannot be extended.
- Saved rows cannot be corrected, because there is no approval process.
- A wrong date can be accepted if it follows all the rules.
- The database and reports are not encrypted, so they need protected folders.

## Future improvements

- Finish and test the Power BI dashboard.
- Add login, permissions, and a central database for several users.
- Record approved due date extensions without replacing the original date.
- Add an approved process for corrections.
- Use an approved document system for evidence.
- Schedule reports and drafts, but keep the human review before sending.

## More documentation

- [Technical documentation (Spanish)](docs/DOCUMENTACION_TECNICA.md)
- [Power BI dashboard guide (Spanish)](powerbi/GUIA_DASHBOARD.md)
