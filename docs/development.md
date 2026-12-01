# Development

## Setup

Windows, Python 3.12 64-bit.

```
py -3.12 -m venv .venv
.venv\Scripts\python -m pip install -e .
.venv\Scripts\ledgerferry --help
```

## Tests

```
py -3.12 -m unittest discover -s tests -t .
```

The suite needs neither QuickBooks nor the SDK: it runs against a fake request processor, a fake desktop and fake
service readers. A few schema-validation tests use `lxml` and the SDK's XSD files when present (set `QBXML_SCHEMA`
to the folder); without them they are skipped and say why. Tests never write to your real `%LOCALAPPDATA%` or
`%USERPROFILE%\LedgerFerry` folder (`tests/__init__.py` points `LEDGERFERRY_HOME` at a temporary folder).

## Building the Windows program

```
powershell -File scripts\build.ps1 [-Python C:\path\to\python.exe]
```

Needs Python 3.12.10 or newer (64-bit, with tkinter). The script creates `.venv-build`, installs the hash-pinned
build requirements (`packaging/requirements-build.txt`), runs PyInstaller (`packaging/ledgerferry.spec`), smoke-tests
the result twice (in `dist\` and from an unzipped copy, with a minimal `PATH`), and writes
`dist\LedgerFerry-<version>-win64.zip` and its `.sha256`. Pushing a tag `v<version>` runs the same build on GitHub
Actions and publishes a release.

## How it works

| Module | Role |
|---|---|
| `qbxml.py` | The only code that talks to QuickBooks: COM session (`QBXMLRP2.RequestProcessor`, late-bound), the list of allowed query requests, the read-only guard on every outgoing request, response parsing, service and path checks. |
| `spike.py` | Counts records per type and records date ranges and versions. This independent count is the baseline the extraction is reconciled against. |
| `extract.py` | The extractor: slicing by date, paging, storage (`raw/`, `json/`), resume, the report phase, reconciliation, the stall watcher and crash recovery. |
| `reports.py` | The report plan: which of the 93 qbXML report types carry data that exists nowhere else, and for the others, which source and check covers their rows. |
| `report_requests.py` | Turns the plan into concrete requests over the fiscal-year grid; time estimates. |
| `crosscheck.py` | The cross-checks: journal ↔ records, journal ↔ trial balance (accrual and cash basis), posting completeness. |
| `csv_export.py` | Writes `csv/` from `json/` and `reports/`. |
| `checks.py`, `cli.py`, `gui.py` | Environment check, the `ledgerferry` command, the window. |
| `paths.py` | Bundled data and default folders. |
| `data/*.txt` | Lists generated from the QuickBooks SDK's qbXML schema and documentation (request, report and column names, which elements repeat, documented report options) and one measured table (which report options QuickBooks' report engine accepts). Regenerate them with the scripts in `tools/`; never edit by hand. |

### Principles

- **Read-only.** Only `…QueryRq` requests from an explicit allow-list are ever sent; `qbxml.send()` refuses anything
  else. Changing that guard is out of scope for this project.
- **Evidence over assumption.** Every response is stored raw; every claim of completeness is checked against an
  independent source (the baseline count, QuickBooks' own reports). A check that could not run counts as a failure,
  not a pass.
- **Nothing dropped silently.** A refused request is still sent and its status code recorded. Data is only ever
  missing with QuickBooks' own refusal code as the reason.
- **No record content in logs.** Console output and the manifest carry counts, dates, versions and status codes,
  never names, amounts or IDs.

## Regenerating the data files

The SDK (with its `validator` XSD files and `QBSDK_ProGuide.pdf`) must be installed:

```
py -3.12 tools\gen_schema_names.py "C:\Program Files\Intuit\IDN\Common\tools\validator\qbxmlops180.xsd"
py -3.12 tools\gen_report_names.py "C:\Program Files\Intuit\IDN\Common\tools\validator\qbxmlops180.xsd"
py -3.12 tools\gen_repeatable_names.py
py -3.12 tools\gen_report_validity.py <path to QBSDK_ProGuide.pdf>
py -3.12 tools\schema_coverage.py
```
