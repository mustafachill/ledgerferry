# What to export by hand from QuickBooks

LedgerFerry reads everything that the QuickBooks Desktop SDK can return. Some information is not available
through the SDK at all, or only in part. If you are migrating away from QuickBooks, export the items below by
hand from the QuickBooks window and keep them next to your extract.

All nine steps only **read** data. None of them changes the company file. The one exception is the warning in
step 1: **do not run Rebuild Data.**

Where the files go: a `manual-exports\` folder inside the extract folder that LedgerFerry created (for example
`%USERPROFILE%\LedgerFerry\20260115-093000\manual-exports\`). Like the rest of the extract folder, it is readable
only by you.

**LedgerFerry guides you and checks the files; you do the exporting.** It never clicks or types anything in
QuickBooks for these steps.

- **In the window:** after a run, click **Manual exports checklist…** in the summary (or, for any finished extract
  folder, the **Manual exports checklist…** button next to Start, then choose the folder). The checklist shows the
  nine items below, each *To do*, *Done*, *Not needed* or *Check the file*, and a line such as "4 of 9 done".
  Select an item to see why it matters, where it is in QuickBooks, the steps and the warnings. **Open the folder**
  creates `manual-exports\` if needed and opens it. Save each file there under the name given below: while the
  checklist is open, LedgerFerry looks at the folder every few seconds and marks the item *Done* once the file is
  there and is the kind of file it should be (an Excel workbook of that report, a PDF, a PNG screenshot, a
  non-empty text file). A file that is still being written is checked again a moment later. If a file is not what
  its name says, the item shows *Check the file* and why, for example "this does not look like the Audit Trail
  report": export it again under the same name.
- **An item that does not apply** (an empty Memorized Transaction List, a company without memorized reports):
  click **Mark as not needed / empty**, with a short note if you like; **Undo** takes the mark back. The marks are
  saved in `manual-exports\checklist.json`.
- **Lead Center (step 5)** is *Not needed* on its own when the extract read QuickBooks' leads without a refusal.
  `01-qbwin.log` (step 1) is only needed when Verify Data reported a problem.
- **On the command line:** `ledgerferry manual-exports <extract folder>` prints the same checklist, one line per
  item, and exits 0 when every item is Done or Not needed, 1 otherwise.

LedgerFerry reads only the names and sizes of the files in this folder, and of a matching file only as much as it
needs to tell its kind (for an Excel file, whether the report's title is in it). It never shows, logs or copies
what the files contain.

How we know these are missing: the qbXML schema (version 16.0 and later) defines 110 query requests. None of them
returns memorized transactions, memorized reports, users and roles, reconciliations or the Statement of Cash Flows,
and `TemplateQueryRq` returns only a template's name and type (no layout).

---

## 1. Verify Data result

**Why:** it is the only check that the source file itself is consistent. If the file is damaged, an extract can
look incomplete when it is the file that is incomplete.

**Where:** `File → Utilities → Verify Data`

- Verify only reads the file. It can take several minutes on a large file.
- Take a screenshot of the message at the end: press `Win + Shift + S` and select it, then click the notification
  that appears and click **Save** (or take it in the Snipping Tool and click **Save**). "QuickBooks detected no
  problems with your data" means the file is fine.
- If it reports a problem, **do not run Rebuild Data** on your only copy: Rebuild changes the file and cannot be
  undone. Keep the `QBWin.log` file it names, and decide with your accountant how to proceed.

**File:** `01-verify-data.png` (and `01-qbwin.log` if a problem was reported)

## 2. Audit Trail → Excel

**Why:** who changed what, and when. LedgerFerry also requests the `AuditTrail` report through the SDK; the
exported copy lets you compare the two.

**Where:** `Reports → Accountant & Taxes → Audit Trail`

- Set the date range to **All** (the default shows only recent days).
- `Excel → Create New Worksheet → Export`, save as `.xlsx`.
- A large file can exceed Excel's limit of 1,048,576 rows. Excel warns you; split the date range in two and save
  two files ending in `-a` and `-b`.

**File:** `02-audit-trail.xlsx`

## 3. Memorized Transaction List

**Why:** recurring invoices, bills and journal entries. The SDK has no query for them: the extract contains the
transactions they created, but not the rule itself (template, frequency, next date).

**Where:** `Lists → Memorized Transaction List`, then `Memorized Transaction → Print List → Preview → Save as PDF`.
Alternatively `Reports → List → Memorized Transaction Listing` gives the same list with an `Excel` button.
If the list is empty, note that — it is also a result.

**File:** `03-memorized-transactions.xlsx` (or `.pdf`)

## 4. Printed form templates

**Why:** the SDK returns a template's name and type, not its layout (fields, logo, columns, footer text).

**Where:** for each template you actually use (typically invoice, sales order, purchase order), open one existing
transaction that uses it, then `Print → Preview → Save as PDF`. Note the template name shown in the `Template`
drop-down. **Do not save anything**: if QuickBooks asks whether to save changes, answer **No**.

**Files:** `04-template-invoice.pdf`, `04-template-salesorder.pdf`, `04-template-purchaseorder.pdf`, and
`04-template-names.txt` (one line per PDF: which template it shows)

## 5. Lead Center

**Why:** in some editions or setups QuickBooks refuses `LeadQueryRq` (status 3231). If it does, check here whether
there are leads at all.

**Where:** `Company → Lead Center`. Note whether the window opens and how many leads it lists. If LedgerFerry's
summary shows no refusal for `Lead`, you can skip this step.

**Files:** `05-lead-center.png` and `05-lead-center.txt` (one line: opens yes/no, number of leads)

## 6. Users and roles

**Why:** needed to set up permissions in the new system. The SDK has no query for users or roles.

**Where:** `Company → Set Up Users and Passwords → Set Up Users`. Only the company's admin can open it.
Write down each **user name and role**. Never record passwords or password hints.

**File:** `06-users.txt` (one line per user: `name — role`)

## 7. Statement of Cash Flows → Excel

**Why:** this report is not among the SDK's 93 report types. The data behind it is extracted (accounts carry
`CashFlowClassification`, and the ledgers are in the extract), so the exported report is mainly a reference to
compare a rebuilt statement against.

**Where:** `Reports → Company & Financial → Statement of Cash Flows`. Set the dates to whole fiscal years (your
fiscal year starts in the month shown in `Company → My Company`). Export at least one fiscal year; the last three
are recommended, each with `Excel → Create New Worksheet → Export`.

**Files:** `07-cashflow-FY<year>.xlsx`, one per fiscal year

## 8. Bank and credit card reconciliation history

**Why:** the SDK tells you whether each transaction is cleared (`ClearedStatus`), but not the reconciliations
themselves (statement date, ending balance, difference). You need the last reconciliation to continue reconciling
in the new system.

**Where:** `Reports → Banking → Previous Reconciliation`. For each bank and credit card account pick the most recent
reconciliation, tick both `Summary` and `Detail`, and `Display → Excel`. With many accounts, the last reconciliation
date and statement ending balance per account is the minimum. **Only run the report: do not open, undo or change
any reconciliation.**

**Files:** `08-reconciliation-<account>.xlsx`

## 9. Memorized reports

**Why:** the reports the company set up itself (columns, filters, grouping). The SDK runs reports but cannot list
saved report definitions.

**Where:** `Reports → Memorized Reports → Memorized Report List`, then `Memorized Report → Print List → Preview →
Save as PDF`. If the list is empty, note that.

**File:** `09-memorized-reports.pdf`
