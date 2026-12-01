# LedgerFerry

**Get all of your data out of a QuickBooks Desktop company file: complete, read-only and checked.**

[![CI](https://github.com/mustafachill/ledgerferry/actions/workflows/ci.yml/badge.svg)](https://github.com/mustafachill/ledgerferry/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/mustafachill/ledgerferry)](https://github.com/mustafachill/ledgerferry/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Platform: Windows 64-bit](https://img.shields.io/badge/platform-Windows%2064--bit-lightgrey)

LedgerFerry copies everything the QuickBooks Desktop SDK can return from a company file into plain files you own:
spreadsheets (CSV), JSON, and QuickBooks' original answers kept as evidence. It then checks its own work against
QuickBooks' counts and reports and tells you, in plain words, whether everything matched.

It has a simple window for people who have never written a line of code, and a command line for those who
automate.

<p align="center"><img src="docs/images/window.png" alt="The LedgerFerry window: choose the company file, where to save, Check, Start" width="560"></p>

> QuickBooks is a registered trademark of Intuit Inc. LedgerFerry is an independent open-source project and is not
> affiliated with, endorsed by, or sponsored by Intuit.

## Why LedgerFerry exists

Businesses have more choice than ever: open-source ERPs, self-hosted systems, modern AI-assisted accounting. Many of
them stay on an old QuickBooks Desktop anyway, for one reason: **they cannot get their data out**.

QuickBooks Desktop does have an SDK, but using it means writing code against an XML protocol, handling hundreds of
request types, paging, crashes on large reports, and then proving that nothing was missed. Someone who does not
program cannot do that, and the ready-made exporters are paid, partial, or both.

LedgerFerry does that work for you, for free:

- **Anyone can use it.** Download, unzip, choose the company file, click Start. No installation, no Python, no code.
- **Developers can script it.** The same engine runs from the command line with exit codes made for automation.
- **You can trust the result.** The run does not stop at "export finished". It reconciles what it read against
  QuickBooks itself and names anything it could not verify.

Your data is yours. Moving to a better system should not depend on being able to program.

## What you get

| | |
|---|---|
| **Complete** | Every list and transaction type the SDK offers (customers, vendors, items, accounts, invoices, bills, checks, journal entries, payroll, …) with all fields, line items, linked transactions, custom fields and attachments. Plus the reports whose numbers exist nowhere else: journal, cash-basis ledger, trial balances, balance sheets, profit and loss, agings, budgets, inventory valuation, sales tax, 1099 and payroll. |
| **Checked** | Record counts are reconciled against an independent count. Every journal transaction is matched to an extracted record. Journal totals are compared account by account with QuickBooks' own trial balance, on accrual and cash basis. Anything that cannot be verified is named, and the run says so. |
| **Read-only** | Only query requests from a fixed allow-list are ever sent; anything else is refused before it reaches QuickBooks. LedgerFerry never changes the company file and never sends data anywhere. |
| **Unattended** | Large files take hours. If QuickBooks crashes on a large report, LedgerFerry dismisses the crash (always *Don't Send*), reopens the file and continues with a smaller request. An interrupted run resumes where it stopped. |
| **Guided** | A first-time setup guide, a company-file finder, step-by-step progress with a time estimate, a plain summary at the end, and a checklist for the few things the SDK cannot return. |
| **Open formats** | `csv\` opens in Excel; `json\` feeds import tools and migration scripts; `raw\` keeps QuickBooks' original answers as evidence. |

### Measured on Intuit's sample company

Product-based sample company (Rock Castle Construction), QuickBooks Desktop Enterprise 24.0, packaged LedgerFerry:

| Check | Result |
|---|---|
| Records | 9,696 records in 101 record types; 72 of 76 comparable types match QuickBooks' own count exactly, 0 mismatches |
| Journal | 1,149 of 1,149 posting transactions matched to an extracted record |
| Trial balance | 678 accounts compared on accrual and cash basis, 0 mismatches |
| Output | 932 CSV files; 755 report files |
| Robustness | QuickBooks crashed 11–15 times per run on the sample's Audit Trail report; every crash was recovered unattended |
| Repeatability | Repeated runs produced byte-identical records and reports (apart from "as of today" reports) |

A full run took about 50 minutes.

## Quick start

**You need:** Windows 10 or 11 (64-bit), QuickBooks Desktop **2022 or later** (Pro, Premier, Accountant or
Enterprise) and the company's **Admin** login once.

1. Download `LedgerFerry-<version>-win64.zip` from [Releases](https://github.com/mustafachill/ledgerferry/releases)
   and unzip it anywhere.
2. **Work on a copy.** Restore your latest backup to a new folder (see the [user guide](docs/user-guide.md)).
3. **First run only:** open QuickBooks normally (not "as administrator"), log in as Admin and open the company file
   in single-user mode.
4. Run `LedgerFerry.exe`. Choose the company file (or click **Find my company files…**), then click **Start**.
5. **First run only:** QuickBooks asks whether LedgerFerry may access the file. Choose **"Yes, always allow access;
   even when my QuickBooks isn't running"**, click the green **"Learn more about permissions…"** link at the bottom
   (this unlocks the box), type `yes`, then **Continue** and **Done**.
6. Wait for the summary, then click **Open spreadsheets (CSV)**.

The **Help / First-time setup** button in the window shows the same steps.

The build is not code-signed yet, so Windows SmartScreen may say the app is unrecognised: choose **More info → Run
anyway**. Each release lists the zip's SHA-256 so you can verify the download
(`Get-FileHash LedgerFerry-<version>-win64.zip`), and release builds carry a GitHub build provenance attestation.

You normally do **not** need to install the QuickBooks SDK: the component LedgerFerry talks to (`QBXMLRP2`) comes
with QuickBooks Desktop. If **Check** reports it missing, install the QBXMLRP2 runtime from Intuit's QuickBooks
Desktop SDK.

## Command line

The zip also contains `ledgerferry-cli.exe`, the same engine for a terminal. With Python 3.12+ (64-bit) you can
instead install from source: `pipx install .` gives the `ledgerferry` command.

```
ledgerferry check   [--company-file FILE]     is QuickBooks ready? (opens no company file)
ledgerferry count   [--company-file FILE]     count every record type (the baseline)
ledgerferry extract [--company-file FILE] [--out FOLDER] [options]
ledgerferry extract --resume FOLDER           continue an interrupted run
ledgerferry reports FOLDER                    re-run the report phase and the checks
ledgerferry csv     FOLDER                    (re)write the CSV files
ledgerferry manual-exports FOLDER             status of the hand-exported items
ledgerferry --help | <command> --help
```

A full `extract` first counts every record type in the same QuickBooks session (the baseline it reconciles
against) and writes the CSV files at the end (`--no-csv` skips them). `ledgerferry extract --dry-run` prints the
plan and a rough time estimate without connecting.

### Exit codes

| Code | Meaning |
|---|---|
| 0 | Everything was extracted and verified. |
| 1 | Finished, but something did not match or could not be read; the last lines and `manifest.json` name it. |
| 2 | Invalid options, the plan exceeds `--max-requests`, the output folder holds an unfinished run (continue it with `--resume`), or the run was stopped (Ctrl+C or the window's Stop). |
| 3 | The read-only safety check refused a request; nothing was read. |
| 4 | QuickBooks or Windows is not ready (for example QuickBooks started "as administrator", or `QBCFMonitorService` stopped). |
| 5 | The output folder or company file path cannot be used: an existing output folder that is not empty, not yours or a link; a folder inside the company file's folder; a network/UNC path; or QuickBooks has a different company file open. |
| 6 | `extract` or `reports` could not open a session with QuickBooks; nothing was read. On a first run this usually means the permission has not been granted yet (see the [user guide](docs/user-guide.md#2-allow-ledgerferry-to-read-the-file-once-per-company-file)). |

## How it works

```
 QuickBooks Desktop ──(official SDK, qbXML over COM, query requests only)──► LedgerFerry
                                                                               │
   1. count every record type ───────────────────────────────────────────────►│ baseline
   2. read every record, in date slices sized to what QuickBooks can answer ──►│ json\  raw\
   3. read QuickBooks' own reports (journal, trial balances, agings, …) ─────►│ reports\
   4. reconcile counts, match the journal, compare trial balances ───────────►│ manifest.json
   5. write spreadsheets ─────────────────────────────────────────────────────►│ csv\
```

Every finished piece is written to disk at once, so a crash, a power cut or a closed window loses nothing:
**Resume** continues where the run stopped. More detail is in [development](docs/development.md).

## What the SDK cannot give you

Memorized transactions and reports, users and roles, reconciliation history, the Statement of Cash Flows and printed
form layouts are not available through the QuickBooks SDK at all. LedgerFerry does not pretend otherwise: its
**Manual exports checklist** lists each one, tells you exactly where to click in QuickBooks, and checks each file as
you save it. See [manual exports](docs/manual-exports.md).

## Privacy and safety

- Nothing leaves your computer. LedgerFerry has no network code, telemetry or accounts.
- The output folder is created so that only your Windows user can read it, and LedgerFerry warns when it is inside
  OneDrive or another synced folder.
- The output holds your company's complete financial data, including personal data: store it as carefully as the
  company file itself.
- What crash recovery may click, and nothing else, is documented in [SECURITY.md](SECURITY.md).

## FAQ

**Does it change my company file?** No. It only sends read requests from a fixed allow-list; a built-in guard
refuses anything else before it is sent. Still, work on a restored copy, as the guide recommends.

**Do I need a programmer?** No. The window walks you through every step. The command line is optional.

**Which QuickBooks versions?** QuickBooks Desktop 2022 or later (64-bit); tested with Enterprise 24.0.
QuickBooks 2021 and older are 32-bit and not supported by this build. QuickBooks Online is a different product and
is not supported.

**How long does it take?** Intuit's sample company takes about 50 minutes. A file with tens of thousands of
transactions over many years can take several hours, mostly for the cash-basis reports.
`ledgerferry extract --dry-run` prints an estimate for your file.

**The sample company ends with "Finished with notes". Is that a failure?** No. QuickBooks' Audit Trail report on
the sample cannot be fully verified (see [troubleshooting](docs/troubleshooting.md#audit-trail-on-the-sample-company));
every record count and accounting check still matches.

**Can I import the result into another system?** The CSV files open in any spreadsheet and the JSON files are made
for import tools. LedgerFerry itself only exports; mapping into a specific ERP is up to the importer you use.

## Documentation

- [User guide](docs/user-guide.md): preparing the file, running, resuming
- [Output format](docs/output-format.md): every folder and file
- [Manual exports](docs/manual-exports.md): what the SDK cannot return, and how to export it by hand
- [Troubleshooting](docs/troubleshooting.md): exit codes, permissions, crashes
- [Development](docs/development.md): building, testing, how it works

## Contributing

Bug reports and pull requests are welcome; see [CONTRIBUTING.md](CONTRIBUTING.md). **Never attach a company file,
an extract or anything containing company data** to an issue. Element names, status codes, counts and versions are
enough. Report security problems privately as described in [SECURITY.md](SECURITY.md).

## License

[MIT](LICENSE). Third-party components in the Windows build are listed in `THIRD_PARTY_NOTICES.txt`. Built and
tested against the QuickBooks Desktop SDK 18.0 schema (qbXML 18.0); the SDK itself is not redistributed.
