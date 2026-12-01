# LedgerFerry user guide

This guide is for accountants, bookkeepers and anyone moving a company out of QuickBooks Desktop. No programming
is needed.

LedgerFerry reads **everything the QuickBooks Desktop SDK can return** from one company file: every list (customers,
vendors, items, accounts, …), every transaction with all of its lines, custom fields, attachments, and the
reports whose numbers exist nowhere else (journal, cash-basis ledger, trial balances, balance sheets, profit and
loss, agings, budgets, inventory valuation, sales tax, 1099, payroll). It then **checks its own work** against
QuickBooks' own counts and reports, and tells you plainly whether everything matched.

LedgerFerry **never changes your company file**. It sends only read requests (a built-in guard refuses anything
else), and it sends nothing to Intuit or anyone else. Everything it reads stays on your computer.

## Before you start

| You need | Notes |
|---|---|
| Windows 10 or 11, 64-bit | |
| QuickBooks Desktop 2022 or later (Pro, Premier, Enterprise or Accountant), 64-bit | Tested with QuickBooks Desktop Enterprise 24.0. Older versions (2017–2021) are 32-bit and are not supported by this build. |
| The company file, opened in **single-user mode** | Work on a **copy** (restore a backup), never on the file your team uses every day. |
| The company's **Admin** login | Needed once, to allow LedgerFerry to read the file. |
| Free disk space | Roughly 2–5 times the size of the `.QBW` file. |

### 1. Make a working copy

1. In QuickBooks: `File → Open or Restore Company → Restore a backup copy`, restore your latest backup (`.QBB`) to a
   new folder **inside your own user profile**, e.g. `%USERPROFILE%\Migration\`. (A folder created directly under
   `C:\` can be read and changed by every account on the PC, and Documents is often backed up to OneDrive.)
2. `File → Utilities → Verify Data`. If QuickBooks reports a problem, **do not run Rebuild Data** on your only
   copy; see [manual exports, step 1](manual-exports.md#1-verify-data-result).
3. Make sure the Windows service **QBCFMonitorService** is running (`Win + R` → `services.msc`). If it is stopped,
   start it. QuickBooks needs it to open a company file for another program.
4. Open the company file in QuickBooks in single-user mode, logged in as **Admin**. Do **not** start QuickBooks
   "as administrator"; start it normally.

### 2. Allow LedgerFerry to read the file (once per company file)

QuickBooks asks for this permission **only while the company file is open in QuickBooks**. If QuickBooks is closed,
or no company file is open, the first run cannot connect and no dialog appears; the window then shows these steps.

1. Open QuickBooks normally (not "as administrator"), log in as **Admin** and open the company file in single-user
   mode.
2. In LedgerFerry click **Start**. QuickBooks shows a dialog: *"LedgerFerry without a certificate is requesting your
   permission to access … company file …"*.
3. Choose **"Yes, always allow access; even when my QuickBooks isn't running"**. This allows unattended runs and
   automatic recovery after a QuickBooks crash. ("Yes, whenever my QuickBooks company file is open" also works, but
   then a crash stops the run.)
4. If you want personal data such as Social Security numbers to be included, leave "Allow this application to
   access personal data…" ticked; otherwise those fields come back masked.
5. The box where you must type `yes` stays greyed out at first: **click the green link "Learn more about
   permissions of applications that integrates with QuickBooks"** at the bottom of the dialog (a web page may open;
   you can close it). The box then accepts text. Type `yes`, click **Continue**, then **Done**.

The window's **Help / First-time setup** button shows the same steps at any time; it opens by itself on the first
launch.

QuickBooks remembers this permission **for the program file** (LedgerFerry is not code-signed yet, so QuickBooks
identifies it by its executable). If you move LedgerFerry to another folder or install a new version, QuickBooks
asks again; until it is granted, unattended runs fail with "This application is not allowed to log in
automatically". Note that `LedgerFerry.exe` (the window) starts `ledgerferry-cli.exe` to do the work, so the
permission dialog names the program that actually connects.

You can change this later in `Edit → Preferences → Integrated Applications → Company Preferences → LedgerFerry →
Properties…`. LedgerFerry never grants or changes this permission itself.

## Running LedgerFerry (window)

1. Download `LedgerFerry-<version>-win64.zip` from the project's Releases page, unzip it anywhere, and run
   `LedgerFerry.exe`. Windows SmartScreen may warn that the app is unrecognised (it is not code-signed yet): click
   **More info → Run anyway**. You can compare the zip's SHA-256 with the one published on the Releases page.
The window walks you through four numbered steps:

1. **Company file:** choose your `.QBW` copy. The window remembers it for next time.
2. **Where to save:** defaults to a new folder `%USERPROFILE%\LedgerFerry\<date-time>` in your PC's local time (for
   example `C:\Users\you\LedgerFerry\20260115-093000`). If you choose another folder, it must be **new or empty**
   (if it is not, the window offers a new dated folder inside it), not the company file's own folder, and
   preferably not inside OneDrive or another synced folder: the extract holds the company's complete data, and a
   synced folder uploads it to the cloud. Check and the window warn about OneDrive. Every new Start gets a new
   folder.
3. **Check:** confirms that the QuickBooks SDK is installed, QuickBooks and its service are running at the right
   privilege level, and the company file exists. It does not open the file, so it cannot confirm single-user mode,
   the Admin login or the permission from step 2 above.
4. **Start:** if this copy of LedgerFerry has never connected to this company file and QuickBooks is not running,
   the window first asks you to open it (see "Allow LedgerFerry to read the file"). The run then counts every
   record type, reads every record, reads QuickBooks' reports and checks the result; the window shows
   **Step N of 4**, the time so far and a rough estimate. Intuit's sample company takes about 50 minutes; a large
   file with many years of history can take several hours. Leave the computer on and do not use QuickBooks
   meanwhile.

At the end the window shows a plain summary: **"Everything was extracted and verified"**, or **"Finished with
notes"** with what did not match. **Open spreadsheets (CSV)** opens the `csv` folder; **Open output folder** opens
the whole extract. The full log is under **Details** (with **Copy log**) and is also saved in the output folder as
`ledgerferry-window.log`.

The summary ends with a line such as **"Manual exports: 1 of 9 done"** and a **Manual exports checklist…** button:
a guided list of the nine things QuickBooks' SDK cannot give, which you export by hand from QuickBooks into the
extract's `manual-exports\` folder. The checklist shows the steps for each one and checks each file as it arrives
(see [manual exports](manual-exports.md)). For an older extract, use the **Manual exports checklist…** button next
to Start and choose its folder.

**Recover automatically if QuickBooks crashes** (on by default): QuickBooks sometimes crashes on very large
reports. With this option LedgerFerry closes QuickBooks' error dialog for you (always choosing *Don't Send*, never
*Send*), restarts QuickBooks on the same file and continues with a smaller request. It only acts after QuickBooks
has already crashed. Unattended restarts need the "even when my QuickBooks isn't running" permission.

**Stop** asks the run to stop cleanly (it closes its QuickBooks session) and ends it by force only if it has not
stopped after 45 seconds. **If a run stops** (Stop, power cut, closed window, crash), choose **Resume a stopped
run…** and pick the unfinished output folder. Nothing is lost: finished pieces are kept, and only unfinished ones are
asked again (the run also counts the company file again at its start).

## Running LedgerFerry (command line)

The zip also contains `ledgerferry-cli.exe`, the same program for a terminal (`LedgerFerry.exe` is the window;
with Python, `pipx install .` gives the `ledgerferry` command). In the examples below, `ledgerferry` stands for
either:

```
ledgerferry check   --company-file "%USERPROFILE%\Migration\Company.QBW"
ledgerferry extract --company-file "%USERPROFILE%\Migration\Company.QBW"
ledgerferry extract --resume "%USERPROFILE%\LedgerFerry\20260115-093000"
ledgerferry csv "%USERPROFILE%\LedgerFerry\20260115-093000"
ledgerferry manual-exports "%USERPROFILE%\LedgerFerry\20260115-093000"
```

`manual-exports` prints the [manual exports](manual-exports.md) checklist of a finished extract, one line per item
(*To do*, *Done*, *Not needed* or *Check the file*), and exits 0 when every item is Done or Not needed, 1 otherwise
(5 when the folder is not a finished extract).

`ledgerferry --help` and `ledgerferry <command> --help` list every option. Exit codes are in
[troubleshooting](troubleshooting.md#exit-codes).

## What you get

See [output format](output-format.md). In short:

- `csv\` — one spreadsheet per record type (`Customer.csv`, `Invoice.csv`, …), one per kind of line
  (`Invoice.InvoiceLineRet.csv`), and the reports (`csv\reports\`). Open them in Excel.
  Values are written exactly as QuickBooks holds them. A text field that starts with `=`, `+`, `-` or `@` (for
  example a payee name imported from a bank feed) can be read by Excel as a formula; prefer **Data → From
  Text/CSV** in Excel, which lets you import columns as text, over double-clicking the file.
- `json\` — the same records as JSON lines, for developers and import tools.
- `raw\` — QuickBooks' original answers, compressed, as evidence.
- `reports\`, `manifest.json` — the reports and the run's own summary and checks.

**The output contains your company's full financial data, including personal data. Store it as carefully as the
company file itself.** LedgerFerry creates the output folder so that only your Windows user can read it.

## What LedgerFerry cannot read

A few things are not available through the QuickBooks SDK at all: memorized transactions and reports, users and
roles, reconciliation history, the Statement of Cash Flows, and the layout of printed forms. Export them by hand;
the window's **Manual exports checklist…** guides you through each one and checks the files: see
[manual exports](manual-exports.md).
