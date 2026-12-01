# Output format

One run writes one **extract folder** (by default `%USERPROFILE%\LedgerFerry\<yyyymmdd-hhmmss>`). It contains the
complete company data as QuickBooks returned it, in three equivalent forms, plus the run's own checks.

```
<extract folder>\
  csv\                      spreadsheets (format v1, below)
    <Type>.csv
    <Type>.<ChildKind>.csv
    <Type>.<ChildKind>.<GrandchildKind>.csv
    reports\<report>.csv
    summary.json            files and row counts of the CSV export
  json\<Type>.ndjson        one JSON record per line
  reports\<report>.json     report payloads (and <report>.c<N>.json, see below)
  raw\<Type>\...xml.gz      QuickBooks' original qbXML answers, gzip-compressed
  attachments\              attached documents, with index.ndjson
  manifest.json             what was read, the checks and their results
  checkpoint.json           resume state (used by --resume)
  report-*.ndjson, crosscheck-findings.ndjson   bookkeeping of the report phase and checks
  manual-exports\           your own exports from QuickBooks (made by the checklist; see manual-exports.md)
    checklist.json          the items you marked as not needed, with your notes
```

**All values are QuickBooks' own text.** Amounts, dates, quantities and IDs are written exactly as QuickBooks
returned them (strings), so nothing is rounded or reformatted.

**Sensitive data.** The folder holds the whole company's data, including personal data (addresses, tax IDs, and —
if the company admin allowed it — Social Security numbers and card numbers). LedgerFerry makes the folder readable
only by the Windows user who ran it. Treat it like the company file.

## CSV (format v1)

This layout is stable within major version 1 of LedgerFerry; tools may rely on it.

- **Encoding:** UTF-8 with BOM (Excel opens it correctly), CRLF line endings, RFC 4180 quoting.
- **Cells are verbatim.** A value that starts with `=`, `+`, `-` or `@` is written as is. If you open the files in
  a spreadsheet program, it may interpret such a value as a formula; keep that in mind before opening CSVs from a
  company file you do not trust.
- **One file per record type:** `csv\<Type>.csv` (e.g. `Customer.csv`, `Invoice.csv`), one row per record. Nested
  single objects become dotted columns: `CustomerRef.ListID`, `CustomerRef.FullName`, `BillAddress.City`. Repeated
  children are not in this file.
- **One file per repeated child kind:** `csv\<Type>.<ChildKind>.csv` (e.g. `Invoice.InvoiceLineRet.csv`,
  `Invoice.LinkedTxn.csv`, `Customer.DataExtRet.csv`) with the columns
  - `ParentID` — the parent record's `TxnID` (transactions) or `ListID` (lists);
  - `LineNo` — the child's position in its parent, starting at 1;
  - then the child's own fields, flattened the same way.
- **Nested repeated children** (for example the lines inside an item group line) go to
  `csv\<Type>.<ChildKind>.<GrandchildKind>.csv` with `ParentID`, `ParentLineNo`, `LineNo`. Deeper levels add
  `ParentLineNo1`, `ParentLineNo2`, ….
- **Which children are "repeated"** is decided by the qbXML schema (an element that may occur more than once under
  its parent), not by your data, so the same QuickBooks version always produces the same set of files.
- **Columns** are discovered from the data: key columns first, then fields in the order they first appear. Two runs
  on the same data produce byte-identical files.
- **Reports:** `csv\reports\<report>.csv`, a leading `RowType` column (`data`, `text`, `subtotal`,
  `total`) followed by the report's own column titles, in QuickBooks' row order.
- `csv\summary.json` lists every file written and its row count. Re-running `ledgerferry csv <folder>` rewrites
  the CSVs and removes CSV files that no longer correspond to the data.

## JSON lines (`json\<Type>.ndjson`)

One line per record: `{"ret": "<element name, e.g. InvoiceRet>", "data": {...}}`. Element names are QuickBooks'
qbXML names; XML attributes appear as `@name`, mixed text as `#text`; a repeated child is a JSON list. This is the
most faithful machine-readable form and the one import tools should use.

## Reports (`reports\<report>.json`)

One file per requested report slice (for example one month of the journal). `{"ret": ..., "data": ...}` with
QuickBooks' column descriptors and rows. A report QuickBooks refused is stored as `null` with its status code in the
manifest. When a report had to be asked again with a different set of columns, the answer is stored as
`<report>.c<N>.json` (N = number of columns).

## Raw answers (`raw\`)

Every qbXML response, gzip-compressed, with its SHA-256 recorded. This is the evidence: every record in `json\`
and `csv\` can be traced back to the exact answer QuickBooks gave.

## manifest.json

The run's summary, without record content: the company file, the QuickBooks and qbXML versions, the arguments,
per-type counts and their reconciliation against the baseline count, report outcomes, refusals with QuickBooks'
status codes, the cross-check results, and `unverified` (anything that could not be checked). A run that could
not verify something exits non-zero and names it here.
