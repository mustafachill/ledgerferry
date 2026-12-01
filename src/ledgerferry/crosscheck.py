#!/usr/bin/env python3
"""The cross-checks: does QuickBooks' own ledger agree with what we read?

The per-type reconciliation compares every record type against the spike's
own counts. Both sides of that comparison come out of the same family of
queries, so it proves we read *as many records as the spike counted* -- not
that we read *what QuickBooks thinks is in the file*. This module makes the
comparisons that cross that line:

  * **R3, the Journal cross-check.** For every Journal slice the run stored,
    the transactions QuickBooks' ledger names against the transactions our own
    queries returned, **both directions, keyed on `TxnID`**. A Journal report's
    type column carries UI display strings ("Bill Pmt -Check"), not the qbXML
    identifiers our NDJSON files are named after (`BillPaymentCheck`), and that
    mapping is not derivable from the schema -- so the key is the `TxnID`, which
    either exists in the extracted records or does not, and the label->type
    mapping is **derived from the matched pairs** and reported as an output.
  * **The posting classification is not available.** It would be
    QuickBooks' own answer, read off the Journal's two
    `ReportPostingStatusFilter` passes rather than a hand-written list.
    QuickBooks refuses that element for the `Journal` report type (3151),
    while `GeneralLedger` -- the same request minus that one child --
    answers. No `IncludeColumn` value carries a posting status either, so
    there is nothing else in a Journal response to read the classification
    from, and no substitute is invented here. The `posting` block reports
    `not_applicable` with that reason (`POSTING_NOT_APPLICABLE`), the Journal
    is still asked for -- without the child, because the Journal is what the
    whole GL cross-check reads -- and the zero-sum and R2 run on the single
    unfiltered pass.
  * **The zero-sum check.** Journal lines must sum to zero per `TxnID`.
  * **R2, cumulative detail versus TrialBalance**, per account.

Everything here is pure: no COM, no network, no filesystem. It is given
already-parsed report payloads and already-collected `TxnID` sets, so it is
reviewable against Intuit's schema and the response shapes alone, and the
I/O that feeds it stays in `extract.py` next to the `Store` that wrote them.

**Nothing in here is hand-mapped.** The three things a reader should check:

  * a column is identified by the value QuickBooks puts in `ColDesc/ColType`,
    which is an **enumeration of the 18.0 schema** (103 values), and by
    `ColDesc/@dataType` (13 values) -- never by `ColTitle/@value`, which is
    rendered text;
  * the transaction-type mapping is derived from matched `TxnID`s and is read
    by nothing;
  * which types post is not answered at all, and says so.

**No record content leaves the extract root through this module.** What it
returns is counts, type names, QuickBooks' own transaction-type labels (a
product vocabulary, bounded by `_LABEL_RE`, never a customer's name) and
reason keys. `TxnID`s, account names and amounts are record content: they go
into the caller's findings file inside the extract root and nowhere else.
"""

from __future__ import annotations

import collections
import decimal
import re

__all__ = [
    "ROW_KINDS", "DATA_ROW", "columns_of", "rows_of", "parse_amount",
    "column_map", "payload_column_map", "column_map_summary",
    "column_map_structure_holds",
    "COLUMN_MAP_BROKEN",
    "JournalCrossCheck", "TrialBalanceCheck", "CashLedger",
    "derive_label_mapping",
    "CROSSCHECK_REASONS", "FAILURE_REASONS",
]


# ---------------------------------------------------------------------------
# The report response, as the schema declares it
# ---------------------------------------------------------------------------
#
# `ReportData` is an unbounded xsd:choice over these four row elements
# (`qbxml180.xsd`; the suite re-derives this tuple from the schema, so a fifth
# row element in a newer SDK fails by name instead of being silently
# ignored). Every one of them carries a required `rowNumber`, and the numbers
# are contiguous over the whole response across the four kinds, so document
# order survives the JSON conversion's grouping by element name.
ROW_KINDS = ("DataRow", "TextRow", "SubtotalRow", "TotalRow")
DATA_ROW = "DataRow"

# The `ColType` values this module reads. Each is a value of the schema's own
# `ColType` enumeration **and** of the `IncludeColumn` enumeration we ask for,
# which is what makes reading them a schema fact rather than a hand-written
# table of QuickBooks' rendered column headings. The suite asserts all six are
# in both vendored enumerations.
TXN_ID_COLUMN = "TxnID"
TXN_TYPE_COLUMN = "TxnType"
ACCOUNT_COLUMN = "Account"
DEBIT_COLUMN = "Debit"
CREDIT_COLUMN = "Credit"
AMOUNT_COLUMN = "Amount"
READ_COLUMNS = (TXN_ID_COLUMN, TXN_TYPE_COLUMN, ACCOUNT_COLUMN,
                DEBIT_COLUMN, CREDIT_COLUMN, AMOUNT_COLUMN)
# The report types whose ROWS a reader of this module reads by those
# columns: `JournalCrossCheck` reads the Journal, `CashLedger` the Cash
# GeneralLedger. (`TrialBalanceCheck` reads amounts by dataType and is not
# column-probed.) R5's probe asks the proof columns first only for these:
# InventoryValuationDetail offers no Debit, Credit or Account, and requiring
# them there would fail a type no proof reads.
JOURNAL_REPORT_TYPE = "Journal"
CASH_LEDGER_REPORT_TYPE = "GeneralLedger"
COLUMN_READ_REPORT_TYPES = (JOURNAL_REPORT_TYPE, CASH_LEDGER_REPORT_TYPE)

# `ColDesc/@dataType` is the schema's own answer to "is this column money?".
# It is read instead of a list of amount-ish `ColType` values because
# QuickBooks can type BOTH value columns of a TrialBalance `Amount` while the
# enumeration also has `Debit` and `Credit`: the data type is the fact that
# holds whatever QuickBooks chose to call the column.
AMOUNT_DATA_TYPE = "AMTTYPE"

# A rendered amount. Two sources, and the regex is the union of what both
# allow, deliberately a superset of neither more nor less:
#
#   * **Observed** over a full set of stored report responses -- every
#     `@value` of every numeric column (AMTTYPE, PRICETYPE, QUANTYPE,
#     PERCENTTYPE, INTTYPE), digits masked: all of the form `-?d+(.d+)?`. No
#     thousands separator, no parentheses, no trailing sign, no currency
#     symbol, and not one cell missing its `@value` attribute.
#   * **The schema** (`qbxmltypes180.xsd`), which is the authority for the
#     formats QuickBooks may emit that were not observed:
#     `AMTTYPE` is `([+\-]?[0-9]{1,13}(\.[0-9]{2})?)?` and
#     `PRICETYPE`/`QUANTYPE` `([+\-]?[0-9]{1,10}(\.[0-9]{1,5})?)?`. So a
#     leading **`+`** is legal and so is the **empty string** -- neither of
#     which was observed. The leading `+` is accepted here; the empty string
#     is not an amount at all and is `blank_amount()` below.
#
# The decimal count is left unbounded: that is wider than any of the three
# patterns, and a parser that tolerates a format QuickBooks never emits costs
# nothing, while one that REQUIRES the absence of an unobserved format is the
# live risk (`Debit`/`Credit` rendering in a Journal is schema-derived, not
# observed).
#
# A non-blank value this does not match is **unparseable**, which is a reason
# key and a failure -- never a zero and never a dropped row.
_AMOUNT_RE = re.compile(r"\A[+-]?\d+(?:\.\d+)?\Z")

# Two amounts agree when they differ by less than half a cent. Every figure
# compared here is rendered to two decimals by QuickBooks itself, so an exact
# comparison would turn its own rounding into a mismatch, while anything
# looser would hide a real one-cent difference.
TOLERANCE = decimal.Decimal("0.005")

# QuickBooks' own transaction-type label, as it may appear in the manifest: a
# product vocabulary ("Bill Pmt -Check", "General Journal", "Sales Receipt"),
# bounded so that no row value can reach the manifest through this slot even
# if QuickBooks ever renders something else there. A label outside the class
# is replaced by UNSAFE_LABEL and counted.
_LABEL_RE = re.compile(r"\A[A-Za-z0-9][A-Za-z0-9 ./&+()'-]{0,39}\Z")
UNSAFE_LABEL = "<unsafe>"


def _listed(node):
    """A child that may be one element or many, always as a list.

    `extract.to_json` collapses a repeated tag into a list and leaves a single
    occurrence as an object, so every reader of a converted response has to
    accept both: a report with one `ColTitle` per `ColDesc` gives an object
    and one with two gives a list.
    """
    if node is None:
        return []
    if isinstance(node, list):
        return [item for item in node if isinstance(item, dict)]
    return [node] if isinstance(node, dict) else []


def report_data(payload):
    """The `ReportRet` body of a stored report, or None.

    A stored report is `{"ret": <element name>, "data": {...}}`
    (`Extractor._send_report`), and a refused or empty response stores
    `null` -- which is not a readable slice and must not read as an empty one.
    """
    if not isinstance(payload, dict):
        return None
    data = payload.get("data")
    return data if isinstance(data, dict) and payload.get("ret") else None


def reported_basis(payload):
    """The basis QUICKBOOKS says it rendered a report on, or None.

    `ReportRet` declares `ReportBasis` with `minOccurs="0"` (`qbxml180.xsd`),
    and QuickBooks normally fills it. The Cash GeneralLedger reads it to
    refuse a slice QuickBooks rendered on another basis
    (`cash_ledger_basis_not_cash`).

    The Journal does NOT scope itself by it: QuickBooks refuses the
    `ReportBasis` request child for the `Journal` (3151, named in its own
    message) because a Journal is the entries as entered, so the plan sends
    it with no basis and its sums are basis-free. What a Journal response
    echoes is only recorded (`basis_echoed`): on a company file whose report
    preference is Cash it may say Cash about the same entries, and scoping by
    it would make every Journal proof sum nothing.
    """
    data = report_data(payload)
    value = (data or {}).get("ReportBasis")
    return value if isinstance(value, str) and value else None


def columns_of(data):
    """{colID: (ColType, dataType)} of one response.

    `colID` is what a row's `ColData` carries, and a row carries only the
    columns it has a value for: a TrialBalance declares three
    columns and every account row holds two of them (the label and ONE of the
    two amount columns). So a cell is found by its `colID` and never by its
    position in the row.
    """
    out = {}
    for desc in _listed((data or {}).get("ColDesc")):
        col_id = desc.get("@colID")
        col_type = desc.get("ColType")
        if not isinstance(col_id, str):
            continue
        out[col_id] = (col_type if isinstance(col_type, str) else None,
                       desc.get("@dataType"))
    return out


def ids_of(columns, col_type):
    """Every colID whose `ColType` is `col_type`, in colID order."""
    return [col_id for col_id in sorted(columns, key=_as_int)
            if columns[col_id][0] == col_type]


def amount_ids(columns):
    """Every colID whose `@dataType` is AMTTYPE, in colID order."""
    return [col_id for col_id in sorted(columns, key=_as_int)
            if columns[col_id][1] == AMOUNT_DATA_TYPE]


def _as_int(value):
    try:
        return (0, int(value))
    except (TypeError, ValueError):
        return (1, str(value))


Row = collections.namedtuple("Row", "kind number cells label row_type")


def rows_of(data, kinds=(DATA_ROW,)):
    """Every row of a response of the given kinds, in `rowNumber` order.

    `cells` is {colID: value} and carries only the cells the row has;
    `label` is `RowData/@value` (the row's own subject -- the account on a
    TrialBalance row) and `row_type` its `@rowType`, an enumeration of 24
    values in the schema.
    """
    out = []
    section = (data or {}).get("ReportData")
    if not isinstance(section, dict):
        return out
    for kind in kinds:
        for row in _listed(section.get(kind)):
            cells = {}
            for cell in _listed(row.get("ColData")):
                col_id, value = cell.get("@colID"), cell.get("@value")
                if isinstance(col_id, str) and isinstance(value, str):
                    cells[col_id] = value
            row_data = row.get("RowData")
            row_data = row_data if isinstance(row_data, dict) else {}
            label = row_data.get("@value")
            out.append(Row(
                kind=kind, number=_as_int(row.get("@rowNumber")), cells=cells,
                label=label if isinstance(label, str) else None,
                row_type=row_data.get("@rowType")))
    out.sort(key=lambda row: row.number)
    return out


def blank_amount(text):
    """True when a cell holds no amount at all, which is not an error.

    The schema makes the empty string a legal `AMTTYPE` (the whole pattern is
    optional), so an empty cell means "no figure here" and must not be
    counted as unparseable -- otherwise a legal response would raise a reason
    and fail the run. It must equally not be read as `0.00`: `_row_amount`
    skips it and `TrialBalanceCheck` treats the column as absent for that row,
    which is what an absent `@value` already means.
    """
    return not isinstance(text, str) or not text.strip()


def parse_amount(text):
    """A rendered amount as a Decimal, or None when it is not one.

    None is never treated as zero anywhere in this module: it is counted, it
    raises a reason key, and it fails the run. An amount nobody can read must
    not empty the denominator of a comparison and leave it looking clean.
    """
    if not isinstance(text, str):
        return None
    value = text.strip()
    if not _AMOUNT_RE.match(value):
        return None
    try:
        return decimal.Decimal(value)
    except decimal.InvalidOperation:       # pragma: no cover - regex-guarded
        return None


def safe_label(text):
    """One transaction-type label, as the manifest may carry it."""
    if isinstance(text, str) and _LABEL_RE.match(text.strip()):
        return text.strip()
    return UNSAFE_LABEL


# ---------------------------------------------------------------------------
# Does the response's column map hold? (every report, before storage)
# ---------------------------------------------------------------------------
#
# A report response describes its columns in `ColDesc colID=N` (with
# `ColType` and `@dataType`) and every row cell says which column it belongs
# to with `ColData colID=N`. Everything that reads a report -- the stored
# `reports/<key>.json`, R2, R3, R2-Cash, the zero-sum -- maps a cell to its
# column by that `colID`. **For some `IncludeColumn` sets QuickBooks breaks
# the mapping, silently and with status 0**: asked for many columns it can
# declare fewer (a smaller `NumColumns`) while the cells run to a higher
# colID, so from the first phantom slot on every cell sits under its
# neighbour's `ColType` -- dates under `Debit`, the TxnIDs in an undeclared
# colID and the declared TxnID column empty on every row. The same happens
# in `GeneralLedger` and `TxnDetailByAccount`.
#
# **The fault has a second, in-range form**: a response can declare fewer
# columns than were requested (some requested columns missing, the rest plus
# `Blank`) while every cell's colID IS declared and `NumColumns` is right --
# but the values sit under the wrong columns, mostly text columns that check
# nothing (amounts under `SSNOrTaxID`, `Date`/`Account`/`Debit`/`Credit`
# empty). Structure and values both pass; only the DECLARED SET shows it.
#
# So the primary rule is the declared set: **a response to a request that
# carries `IncludeColumn` must declare exactly the requested columns plus
# the `Blank` column** (as a multiset of `ColType`s). It separates the broken
# cases from the exact ones, and it needs no row: a ZERO-ROW answer still
# declares its columns, with the same ones undeclared as a populated answer.
# A response to a request with no `IncludeColumn` (QuickBooks' default
# layout: TrialBalance, the statements) has no requested set, and keeps the
# other checks only.
#
# The other checks, on every response:
#
#   * every cell's colID is one a `ColDesc` declares;
#   * `NumColumns` equals the number of `ColDesc`s (and no colID is declared
#     twice);
#   * no non-empty cell value CLASHES with its column's declared
#     `@dataType` class -- the column's, not a cell's own optional
#     `@dataType`, because the column's declaration is the claim under test.
#
# The value guard counts only type-CLASS clashes, never a format: a
# date-shaped value under a numeric column, a number-shaped value under a
# date column, a date- or number-shaped (or over-long) value under an
# `IDTYPE` column. It does not check each type's exact schema pattern,
# because QuickBooks' real rendering is wider than the schema: `UnitPrice`
# cells in e-notation (shape `<d>e-<d>.<d>`) appear in correctly mapped
# default-layout responses, and the amount pattern rejected them. A rendering
# can never fail a run here; a shifted column still does, because a shift
# puts a value of one class under another. `STRTYPE`, `ENUMTYPE`, `BOOLTYPE`,
# `GUIDTYPE`, `TIMEINTERVALTYPE` and an unknown dataType check nothing.
_DATE_SHAPED_RE = re.compile(r"\A\d{4}-\d{1,2}-\d{1,2}(?:[T ].*)?\Z")
_NUMBER_SHAPED_RE = re.compile(
    r"\A[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+(?:\.\d+)?)?\Z")
_ID_MAX_LENGTH = 36
# QuickBooks' own ID shapes (observed on the Rock Castle sample): every
# TxnID / TxnLineID / ListID is hex digits, a dash and decimal digits, except
# some ListIDs, which are 13 decimal digits followed by 3 base-62 characters
# (`[0-9A-Za-z]`, e.g. `<13 digits>a9A`, `<13 digits>aaa`). Both can LOOK like
# a number in e-notation: a TxnID such as `<digits>E-<digits>` was read by the
# guard as a number, so every Journal / GeneralLedger answer over a month
# holding one of them "contradicted" its TxnID column and R5's probe dropped
# TxnID -- the one column every completeness proof keys on. An IDTYPE value of
# one of these shapes is an ID whatever float() thinks; a shifted amount
# (`12.50`: a decimal point), a signed number, a date or an over-long value
# still clashes, because none of those has an ID's shape.
_QB_ID_SHAPED_RE = re.compile(
    r"\A(?:[0-9A-Fa-f]+-\d+|\d{13}[0-9A-Za-z]{3})\Z")
DATA_TYPE_CLASSES = {
    "AMTTYPE": "number", "PRICETYPE": "number", "QUANTYPE": "number",
    "PERCENTTYPE": "number", "INTTYPE": "number",
    "DATETYPE": "date", "DATETIMETYPE": "date",
    "IDTYPE": "id",
}
# The `ColType` QuickBooks declares beside the requested ones, on every exact
# answer (colID 1, the row-label column).
BLANK_COLUMN = "Blank"
COLUMN_MAP_BROKEN = "column_map_broken"

ColumnMap = collections.namedtuple(
    "ColumnMap",
    "ok col_desc num_columns cells undeclared contradicting duplicated "
    "data_rows declared missing unrequested clashing",
    defaults=((), 0, ()))
"""What one response's column map measured. Counts and schema names only.

`ok`            True when every check holds. A response with no
                `ReportRet` holds trivially: it labels nothing.
`col_desc`      how many `ColDesc`s it declared; `num_columns` its own
                `NumColumns` (None when absent or not a number).
`cells`         how many `ColData` cells its rows carry, of every row kind.
`undeclared`    cells whose colID no `ColDesc` declares.
`contradicting` non-empty values whose shape clashes with their column's
                declared `@dataType` class.
`duplicated`    `ColDesc`s whose colID another one already declared.
`data_rows`     how many `DataRow`s it carried. With none the value guard
                had nothing to check; the declared-set rule still applies.
`declared`      the `ColType`s it declared, in colID order: schema
                enumeration values, which the probe compares with what it
                asked for.
`missing`       the requested columns (and `Blank`) it did NOT declare, in
                request order. Empty when nothing was requested.
`unrequested`   how many declared `ColType`s were neither requested nor
                `Blank`. 0 when nothing was requested.
`clashing`      `contradicting` per column, as `<ColType>=<count>`
                strings in colID order -- schema names and counts only, so
                the probe's trace can say WHICH column a value clashed
                under.
"""


def value_fits(data_type, value):
    """True unless `value`'s shape clashes with `data_type`'s class.

    An empty value fits every type: the schema allows the empty string for
    all of them, and a cell with no figure is not a shifted cell.
    """
    if not isinstance(value, str) or not value.strip():
        return True
    kind = DATA_TYPE_CLASSES.get(data_type)
    text = value.strip()
    if kind == "number":
        return not _DATE_SHAPED_RE.match(text)
    if kind == "date":
        return not _NUMBER_SHAPED_RE.match(text)
    if kind == "id":
        if len(text) <= _ID_MAX_LENGTH and _QB_ID_SHAPED_RE.match(text):
            return True
        return not (len(text) > _ID_MAX_LENGTH
                    or _DATE_SHAPED_RE.match(text)
                    or _NUMBER_SHAPED_RE.match(text))
    return True


def column_map(data, requested=None, blank=True):
    """The column-map check of one report response's `ReportRet` body.

    `data` is the body in `extract.to_json`'s shape (what `report_data`
    returns), or None for a response that carried no `ReportRet`.
    `requested` is the `IncludeColumn` values the request carried; when it
    is non-empty the response must declare exactly those plus `Blank`.
    `blank=False` drops the `Blank` from that expectation, for a type R5's
    probe MEASURED as answering every request without one
    (`report_requests.NO_BLANK`); it is never a guess.
    """
    columns, declared, col_desc, duplicated = {}, [], 0, 0
    clashes, names = collections.Counter(), {}
    for desc in _listed((data or {}).get("ColDesc")):
        col_desc += 1
        col_id = desc.get("@colID")
        if not isinstance(col_id, str):
            continue
        if col_id in columns:
            duplicated += 1
            continue
        columns[col_id] = desc.get("@dataType")
        col_type = desc.get("ColType")
        if isinstance(col_type, str):
            declared.append((_as_int(col_id), col_type))
            names[col_id] = col_type
    num_columns = (data or {}).get("NumColumns")
    try:
        num_columns = (int(num_columns) if isinstance(num_columns, str)
                       else None)
    except ValueError:
        num_columns = None
    cells = undeclared = contradicting = data_rows = 0
    section = (data or {}).get("ReportData")
    if isinstance(section, dict):
        for kind in ROW_KINDS:
            for row in _listed(section.get(kind)):
                if kind == DATA_ROW:
                    data_rows += 1
                for cell in _listed(row.get("ColData")):
                    cells += 1
                    col_id = cell.get("@colID")
                    if col_id not in columns:
                        undeclared += 1
                    elif not value_fits(columns[col_id], cell.get("@value")):
                        contradicting += 1
                        clashes[col_id] += 1
    declared_names = tuple(name for _key, name in sorted(declared))
    missing, unrequested = (), 0
    if data is not None and requested:
        wanted = tuple(requested) + ((BLANK_COLUMN,) if blank else ())
        expected = collections.Counter(wanted)
        have = collections.Counter(declared_names)
        short, out = expected - have, []
        for name in wanted:
            if short[name] > 0:
                short[name] -= 1
                out.append(name)
        missing = tuple(out)
        unrequested = sum((have - expected).values())
    # `NumColumns` is required by the schema; a response without it has
    # nothing to compare, and that alone is not the fault.
    count_ok = num_columns is None or num_columns == col_desc
    ok = (not undeclared and not contradicting and not duplicated
          and count_ok and not missing and not unrequested)
    clashing = tuple("%s=%d" % (names.get(col_id, "?"), clashes[col_id])
                     for col_id in sorted(clashes, key=_as_int))
    return ColumnMap(ok, col_desc, num_columns, cells, undeclared,
                     contradicting, duplicated, data_rows, declared_names,
                     missing, unrequested, clashing)


def payload_column_map(payload, requested=None, blank=True):
    """`column_map` of a stored report payload (`{"ret", "data"}` or None)."""
    return column_map(report_data(payload), requested, blank)


def column_map_structure_holds(check):
    """The first two of `column_map`'s three checks: every cell under a
    declared colID, `NumColumns` equal to the `ColDesc` count, no colID
    declared twice. The value check is left out on purpose -- see
    `extract._load_report`."""
    return (not check.undeclared and not check.duplicated
            and (check.num_columns is None
                 or check.num_columns == check.col_desc))


def column_map_summary(check):
    """One line of counts for a broken map: what the sidecar line carries.

    Counts and the reason key only -- never a value or a title -- so it may
    go wherever a redacted message may.
    """
    return ("%s: %d of %d cells under an undeclared colID, %d values "
            "contradict their column's dataType, NumColumns %s for %d "
            "ColDesc (%d duplicated), %d requested columns undeclared, %d "
            "declared unrequested"
            % (COLUMN_MAP_BROKEN, check.undeclared, check.cells,
               check.contradicting,
               "absent" if check.num_columns is None else check.num_columns,
               check.col_desc, check.duplicated, len(check.missing),
               check.unrequested))


# ---------------------------------------------------------------------------
# Why a cross-check did not happen, or failed. Keys only in the manifest.
# ---------------------------------------------------------------------------

# The reasons a cross-check could not be made. Every one of them is the
# answer to "zero must never read as agreement": an empty, unparseable or
# `TxnID`-column-less Journal slice lands here, and a reason here is a
# FAILURE of an unrestricted run, not a footnote (see FAILURE_REASONS).
CROSSCHECK_REASONS = {
    "journal_no_slices":
        "the run stored no Journal slice, so QuickBooks' own ledger was "
        "never compared against the extracted records",
    "journal_slice_unreadable":
        "a Journal slice QuickBooks answered carries no readable TxnID "
        "column, so its transactions could not be compared",
    "journal_no_txns":
        "every Journal slice was readable and named no transaction at all, "
        "while the extraction holds transactions",
    "journal_pass_unknown":
        "a Journal slice could not be attributed to the Posting or the "
        "NonPosting pass, so QuickBooks' posting classification is incomplete",
    # Two shapes of stored Journal slice in one root: some whose keys name a
    # posting pass (`ReportPostingStatusFilter` was sent) and some of the
    # unfiltered Journal. Both are `done`, both cover the same periods, and
    # both would feed the zero-sum and R2's per-account sums -- i.e. every
    # posting counted twice. A wrong sum is worse than a missing one, so this
    # fails rather than guessing which shape to prefer; the remedy is to
    # re-ask that type into a fresh root.
    "journal_mixed_posting_shapes":
        "the root holds both posting-filtered and unfiltered Journal slices, "
        "so the same postings would be summed twice",
    "journal_txn_not_extracted":
        "QuickBooks' Journal names a transaction no query of ours returned",
    "journal_no_amount_columns":
        "the Journal slices carry neither a Debit/Credit pair nor an Amount "
        "column, so lines could not be summed per TxnID",
    # The columns were THERE and a value in them could not be read as a
    # number -- the shape a wrong amount-format assumption actually produces.
    # Counting it and carrying on would empty the zero-sum check's own
    # denominator and leave `{"txns": 0, "unbalanced": 0}` looking clean.
    "journal_amounts_unparseable":
        "a Journal amount cell could not be read as a number, so the lines "
        "of its transaction were not summed",
    "journal_nothing_summed":
        "the Journal named transactions and not one line reached the "
        "per-transaction sum, so the zero-sum check verified nothing",
    # The same family: a posting whose account this code could not read is a
    # figure missing from the per-account detail sum the TrialBalance is
    # compared against. It is not a vacuous pass -- the likely symptom is a
    # loud TrialBalance mismatch -- but an operator reading that mismatch
    # would have no way to learn the cause was a row OUR code dropped rather
    # than a gap in the extraction, and on a one-shot migration a failure
    # nobody can diagnose costs nearly as much as a quiet one. The dropped
    # postings' TxnIDs go to the findings file.
    "journal_row_without_account":
        "a Journal posting carried an amount and no account, so its value is "
        "missing from the per-account detail sum the TrialBalance is "
        "compared against",
    "journal_no_account_column":
        "a Journal slice carries no single Account column, so none of its "
        "postings reached the per-account detail sum",
    "journal_unbalanced":
        "the Journal lines of a transaction do not sum to zero",
    # Two shapes of stored Journal slice in one root, on the basis axis: some
    # whose keys name a `ReportBasis` and some of the basis-free Journal. Both
    # are `done`, both cover the same periods, and both would feed the sums --
    # every posting counted twice, which is the `journal_mixed_posting_shapes`
    # argument one child over.
    "journal_mixed_basis_shapes":
        "the root holds both basis-stated and basis-unstated Journal slices, "
        "so the same postings would be summed twice",
    "records_unreadable":
        "a type the manifest records as extracted could not be read back "
        "from its NDJSON, so the record side of the comparison is incomplete",
    "trial_balance_missing":
        "no TrialBalance slice was stored, so the detail postings were "
        "compared against nothing",
    "trial_balance_no_detail":
        "no detail postings were available to compare the TrialBalance "
        "against",
    "trial_balance_columns":
        "no TrialBalance slice carried a readable amount column",
    # The same rule on this side: a figure nobody can read is a hole in
    # the comparison, and "0 accounts compared" is the one thing that must
    # never read as "every account agreed".
    "trial_balance_unparseable_amounts":
        "a TrialBalance amount cell could not be read as a number, so its "
        "account was not compared",
    "trial_balance_nothing_compared":
        "a TrialBalance slice was read and not one account figure was "
        "compared against the detail postings",
    "trial_balance_accounts_unmatched":
        "a TrialBalance or detail account with a non-zero figure could not "
        "be matched to an extracted Account record, so the comparison does "
        "not cover every account",
    "trial_balance_mismatch":
        "a detail total (with QuickBooks' year-end close applied) does not "
        "equal QuickBooks' own TrialBalance figure for that account",
    "trial_balance_sign_ambiguous":
        "the two TrialBalance amount columns could not be told apart by the "
        "schema or by agreement with the detail postings",
    "trial_balance_inconsistent_window":
        "an equity account matched its own balance in one TrialBalance slice "
        "and its balance plus the year-end close in another, so neither form "
        "holds for it",
    "trial_balance_close_ambiguous":
        "no Account record is QuickBooks' retained-earnings account and more "
        "than one equity account matched only with the year-end close added, "
        "so which one carries the close is not known",
}

# The reverse direction of R3: QuickBooks' own TransactionQuery with
# TransactionPostingStatusFilter Posting names every transaction that posts;
# one that no Journal slice contains is a posting the line-level source lost
# -- even one whose postings cancel per account, which R2's sums cannot see.
CROSSCHECK_REASONS.update({
    "journal_posting_txn_absent":
        "QuickBooks names a posting transaction (TransactionQuery, "
        "TransactionPostingStatusFilter Posting) that no Journal slice "
        "contains, so the Journal is not the complete line-level source",
    "journal_posting_pass_incomplete":
        "the posting pass (TransactionQuery, Posting) was not read to the "
        "end, so a posting transaction missing from the Journal could not be "
        "ruled out",
})

# R2-Cash: the Cash-basis GeneralLedger is planned because
# QuickBooks' cash-basis allocation is a figure stored nowhere else, and its
# completeness is proven against QuickBooks' own TrialBalance at Cash. The
# ledger side's own reasons first -- the same "zero must never read as
# agreement" rule as the Journal's -- then the comparison's, which are the
# TrialBalance reasons above spelled with a `cash_` prefix (derived below,
# never a second hand-written copy), so a failed line says which basis
# disagreed.
CROSSCHECK_REASONS.update({
    "cash_ledger_no_slices":
        "the plan sends the Cash-basis GeneralLedger and the run stored no "
        "slice of it, so QuickBooks' cash-basis allocation was never "
        "compared against its own TrialBalance at Cash",
    "cash_ledger_slice_unreadable":
        "a Cash-basis GeneralLedger slice QuickBooks answered carries no "
        "readable TxnID column, so its postings were not summed",
    "cash_ledger_basis_not_cash":
        "a GeneralLedger slice planned at Cash was reported on another "
        "basis by QuickBooks, so its rows were not summed",
    "cash_ledger_no_amount_columns":
        "the Cash-basis GeneralLedger slices carry neither a Debit/Credit "
        "pair nor an Amount column, so nothing was summed per account",
    "cash_ledger_amounts_unparseable":
        "a Cash-basis GeneralLedger amount cell could not be read as a "
        "number, so its posting is missing from the per-account sum",
    "cash_ledger_row_without_account":
        "a Cash-basis GeneralLedger posting carried an amount and no "
        "account, so its value is missing from the per-account sum",
    "cash_ledger_no_account_column":
        "a Cash-basis GeneralLedger slice carries no single Account column, "
        "so none of its postings reached the per-account sum",
})
# A posting row with no TxnID and no transaction row above it in its slice:
# there is nothing to attribute it to.
CROSSCHECK_REASONS.update({
    "journal_posting_without_txn":
        "a Journal row carries an account and an amount and no TxnID, and no "
        "transaction row precedes it in its slice, so it could not be "
        "attributed to a transaction",
    "cash_ledger_posting_without_txn":
        "a Cash-basis GeneralLedger row carries an account and an amount and "
        "no TxnID, and no transaction row precedes it in its slice, so its "
        "posting could not be attributed",
})
CASH_REASON_PREFIX = "cash_"
CROSSCHECK_REASONS.update({
    CASH_REASON_PREFIX + key: "at Cash basis (R2-Cash): " + text
    for key, text in list(CROSSCHECK_REASONS.items())
    if key.startswith("trial_balance_")})

# **Every** reason above fails an unrestricted run, including the one that
# says the run stored no Journal slice at all. That is the whole point: a
# check that was not made is not a clean check, and a run whose every Journal
# slice QuickBooks refused would otherwise print "N refused reports" and
# exit 0. The three cases where nothing was OWED carry no reason at all
# (NOT_CHECKED below), which is how they stay silent without reading as
# agreement.
FAILURE_REASONS = frozenset(CROSSCHECK_REASONS)

# Why a cross-check was not attempted. The first three are not failures:
# nothing was owed. `nothing_extracted` is the honest case -- with no
# extracted transaction there is no forward direction to judge, and a run
# that read no transaction is already a count mismatch on every transaction
# type. The fourth is a failure, carried as the `journal_no_slices` reason
# beside it.
NOT_CHECKED = {
    "nothing_extracted": "the extraction holds no transaction to compare",
    "partial_extraction": "the extraction was narrowed, so it is not a "
                          "completeness claim",
    "no_root": "no extract root was given, so nothing was read back",
    "records_absent": "the extract root carries no transaction NDJSON at "
                      "all, so there was no record side to compare",
    "no_journal_slices": "the run stored no Journal slice",
    "no_trial_balance_slices": "the run stored no TrialBalance slice",
    "no_detail_postings": "no detail posting was available to compare a "
                          "TrialBalance against",
    "no_comparable_slice": "no TrialBalance slice carried one readable "
                           "amount column per account",
    "nothing_compared": "a TrialBalance slice was read and no account "
                        "figure in it could be compared",
    # An extract root whose manifest has no `report_plan` at all was written
    # before the report plan existed, so it never asked for a Journal and
    # never gave a non-answer. Failing it would be the refused-versus-skipped
    # mistake one level up: a complete run reading red for a check
    # that did not exist when it ran teaches an operator to ignore the exit
    # code.
    "no_cash_ledger_planned": "the report plan does not send the "
                              "Cash-basis GeneralLedger, so R2-Cash was not "
                              "owed",
    "no_report_plan": "this extract root predates the report plan (its "
                      "manifest has no report_plan), so it never asked for "
                      "a Journal",
}

POSTING_PASSES = ("Posting", "NonPosting")
# The one "pass" a Journal slice belongs to once `ReportPostingStatusFilter`
# cannot be sent: QuickBooks' own default posting set, whatever that is. Its
# content is deliberately not named -- the element has no declared schema
# default, so what an unfiltered Journal contains is QuickBooks' choice.
UNFILTERED_PASS = "unfiltered"
# Where a Journal slice's basis came from. `stated` is the plan's own value,
# which only a slice whose key names a `ReportBasis` can have; `basis_free` is
# every slice of a plan that cannot state it: the Journal is the entries as
# entered, and its sums are scoped to that whatever QuickBooks echoes. A root
# holding BOTH shapes is refused (`journal_mixed_basis_shapes`), because the
# two cover the same periods and would sum every posting twice.
BASIS_STATED = "stated"
BASIS_FREE = "basis_free"
BASIS_SOURCES = (BASIS_STATED, BASIS_FREE)
# What `ReportRet -> ReportBasis` echoed on a Journal slice, as
# `basis_echoed` counts it: one of the schema's two values, absent, or
# anything else (counted, never printed).
BASIS_ECHO_VALUES = ("Accrual", "Cash")
BASIS_ECHO_ABSENT = "absent"
BASIS_ECHO_OTHER = "other"
BASIS_ECHOES = BASIS_ECHO_VALUES + (BASIS_ECHO_ABSENT, BASIS_ECHO_OTHER)
# The two values of the `posting` block's own `status`. A block that carries
# counters says `measured`; one that carries a reason says `not_applicable`.
# Spelled out so a reader of `manifest.json` never has to infer which of the
# two shapes they are looking at from which keys happen to be present.
MEASURED = "measured"
NOT_APPLICABLE = "not_applicable"

# Why the posting classification is NOT AVAILABLE, with the code QuickBooks
# answers. Keys only, like every other reason table: the words reach stdout
# and the manifest through this table and nowhere else.
#
# The classification would be QuickBooks' own answer, read off the Journal's
# two ReportPostingStatusFilter passes. QuickBooks refuses that element for
# the `Journal` report type at all: 3151 ("Cannot use the element X in this
# request.") on every slice, while `GeneralLedger` -- the same request with
# the same children minus that one -- answers `done`. So the classification
# cannot be obtained that way, and this module does not invent a substitute:
# no `IncludeColumn` value carries a posting status, so there is nothing else
# in a Journal response to read it from, and a hand-written list of posting
# transaction types is the one thing the classification exists to avoid. The
# section reports `not_applicable` with this reason -- it neither claims a
# classification it does not have, nor fails a run for lacking one.
POSTING_NOT_APPLICABLE = {
    "posting_filter_refused":
        "QuickBooks refuses ReportPostingStatusFilter for the Journal report "
        "type (it answers status 3151), so it is not "
        "sent and the Posting/NonPosting classification "
        "cannot be read off the Journal at all",
}

# R2's windows: which detail postings an account's TrialBalance figure is
# the sum of. QuickBooks applies a VIRTUAL year-end close that no posting
# carries: a balance-sheet account's figure is every posting through the
# slice's end (`cumulative`, R2's own rule); an income-statement account's is
# its postings inside the fiscal year that contains the slice's end
# (`fiscal_year`); and the retained-earnings account's is its own postings
# through the end PLUS the net of every income-statement posting before that
# fiscal year began (`year_end_close`: its FY-to-FY change equals minus the
# previous FY's net income). Which window an account obeys is decided by its
# extracted `AccountType`, a schema enumeration read from the record, never
# by a list of accounts. The form the report names stays `cumulative`, R2's
# own.
WINDOWS = ("cumulative", "fiscal_year", "year_end_close")

# The five `AccountType` values (of the 16 that `qbxml180.xsd` enumerates)
# whose balance QuickBooks closes into retained earnings at each fiscal year
# end: the income-statement accounts. Every other type is a balance-sheet
# account and carries its balance forward.
PROFIT_AND_LOSS_ACCOUNT_TYPES = frozenset({
    "Income", "CostOfGoodsSold", "Expense", "OtherIncome", "OtherExpense"})
# The `SpecialAccountType` value (`qbxml180.xsd`) QuickBooks gives the one
# equity account it closes the year into. When no extracted account carries
# it, the account is DERIVED from the data: the `Equity` account whose
# figure matches only with the close added (`result()["close"]`).
RETAINED_EARNINGS_SPECIAL_TYPE = "RetainedEarnings"
EQUITY_ACCOUNT_TYPE = "Equity"
# How the retained-earnings account was found, as `close.source` reports it:
# by its `SpecialAccountType`, derived from the figures, or not at all.
CLOSE_SOURCES = ("special_account_type", "derived", "none")


# ---------------------------------------------------------------------------
# R3: the Journal cross-check
# ---------------------------------------------------------------------------

class JournalCrossCheck:
    """The Journal's transactions, accumulated slice by slice.

    One instance consumes every stored Journal slice and then answers, against
    the extracted `TxnID` index, in both directions. It keeps counters and
    per-`TxnID` state rather than rows: a long history is thousands of slices
    and tens of thousands of transactions.

    `basis` and `posting` are the slice's own identity, taken from the plan
    (never from a column: no `IncludeColumn` value carries a posting status).
    """

    # The basis the zero-sum check and the TrialBalance comparison run on.
    # The Cash-basis Journal reallocates payments across periods and need not
    # balance per transaction, and `AuditTrail` is a different report
    # type that carries SUPERSEDED versions of the same `TxnID`, so its rows
    # are not one coherent entry -- this class only ever sees `Journal`
    # slices, which is how that exclusion is enforced rather than argued.
    ACCRUAL = "Accrual"

    def __init__(self, classification=None):
        # The posting classification, or why there is none. A dict
        # `{"available": bool, "reason": key, "code": int}`; the default is
        # "available", so a caller that knows nothing about it gets the
        # classification. `extract.cross_checks()` derives it from the
        # child-validity table, which is the only place that knows whether the
        # plan can still send the child.
        self.classification = dict(classification or {"available": True})
        if not self.classification.get("available"):
            reason = self.classification.get("reason")
            if reason not in POSTING_NOT_APPLICABLE:
                raise ValueError("unknown posting reason")
        # TxnID -> the bitmask of passes QuickBooks named it in.
        self._passes = {}
        # TxnID -> its transaction-type label, and how many different ones
        # were seen for it (a conflict is reported, never resolved silently).
        self._labels = {}
        self._label_conflicts = 0
        # The zero-sum accumulator, over the Accrual Posting pass only.
        self._net = {}
        self._net_rows = collections.Counter()
        self._net_nonposting = {}
        # R2's detail side: {account: {slice end date: net}} over the Accrual
        # Posting pass, so a cumulative sum through any date is a filter away.
        self.account_months = collections.defaultdict(dict)
        self.counts = collections.Counter()
        self.pass_slices = collections.Counter()
        # Where each slice's basis came from (`BASIS_SOURCES`), so two
        # generations in one root are visible rather than summed together.
        self.basis_slices = collections.Counter()
        self.basis_echoed = collections.Counter()
        self.reasons = collections.Counter()
        self.unreadable_slices = []
        # The slices whose own shape carried no single `Account`
        # column, and the transactions a posting was dropped from. The
        # TxnIDs go to the findings file (they are record content); the
        # slice keys are ours and may be in the manifest.
        self._no_account_slices = []
        self._accountless = set()
        self._amount_columns_seen = False

    # -- consuming slices ------------------------------------------------
    def add_slice(self, key, payload, basis=None, posting=None, to_date=None,
                  planned=True):
        """One stored Journal slice. True when it was readable.

        `planned` is whether the slice's key is one the plan (or the
        registry it came from) actually spells. A key NEITHER spells is a
        slice this code cannot place, and it must stay `unknown` with its
        reason even while the posting classification is unavailable:
        "the unfiltered Journal" is a statement about a shape we planned, and
        reading an unrecognised key as that shape would feed a slice of
        unknown scope straight into the sums R2 compares against.

        A slice that QuickBooks answered and we cannot read is recorded by key
        and makes the whole cross-check unverified: finding zero transactions
        in it and calling the ledger agreed is the one failure mode this check
        may not have.
        """
        self.counts["slices"] += 1
        if posting in POSTING_PASSES:
            self.pass_slices[posting] += 1
        elif not planned:
            self.pass_slices["unknown"] += 1
            self.reasons["journal_pass_unknown"] += 1
        elif not self.classification.get("available"):
            # There is one pass and it has no name of its own: the element
            # that named them is refused for this report type. A slice here
            # is NOT "unattributable" -- it is the only shape the plan can
            # send -- so it must not raise `journal_pass_unknown`, which is
            # a failure reason about OUR bookkeeping.
            self.pass_slices[UNFILTERED_PASS] += 1
        else:
            self.pass_slices["unknown"] += 1
            self.reasons["journal_pass_unknown"] += 1
        # The basis the plan stated, else none at all: the Journal is
        # BASIS-FREE. QuickBooks refuses `ReportBasis` for it (3151, named in its
        # own message) because a Journal is the entries as entered -- the
        # as-entered side every Journal proof scopes itself to (`ACCRUAL`).
        # Whatever `ReportRet -> ReportBasis` the response echoes is recorded
        # (`basis_echoed`) and decides nothing: a company file whose report
        # preference is Cash may echo Cash on the very same entries, and letting
        # the echo scope the sums would make R2, R3's balance and the zero-sum
        # check sum nothing.
        # The plan's own value WINS where it has one: a slice whose key names a
        # basis means what it says (the same evidence-first rule as
        # `_classified`).
        stated = basis is not None
        echoed = reported_basis(payload)
        self.basis_echoed[echoed if echoed in BASIS_ECHO_VALUES
                          else BASIS_ECHO_ABSENT if echoed is None
                          else BASIS_ECHO_OTHER] += 1
        basis = basis if stated else self.ACCRUAL
        self.basis_slices[BASIS_STATED if stated else BASIS_FREE] += 1
        data = report_data(payload)
        if data is None:
            return self._unreadable(key, "journal_slice_unreadable")
        columns = columns_of(data)
        txn_ids = ids_of(columns, TXN_ID_COLUMN)
        if len(txn_ids) != 1:
            return self._unreadable(key, "journal_slice_unreadable")
        txn_col = txn_ids[0]
        type_ids = ids_of(columns, TXN_TYPE_COLUMN)
        type_col = type_ids[0] if len(type_ids) == 1 else None
        account_ids = ids_of(columns, ACCOUNT_COLUMN)
        account_col = account_ids[0] if len(account_ids) == 1 else None
        debit, credit = (ids_of(columns, DEBIT_COLUMN),
                         ids_of(columns, CREDIT_COLUMN))
        amount = ids_of(columns, AMOUNT_COLUMN)
        signed = None
        if len(debit) == 1 and len(credit) == 1:
            signed = ((debit[0], 1), (credit[0], -1))
        elif len(amount) == 1:
            signed = ((amount[0], 1),)
        if signed:
            self._amount_columns_seen = True
        rows = 0
        # Postings this slice could not attribute to an account, counted per
        # slice so the two causes stay apart: a blank `Account` cell, or no
        # single `Account` column in the response at all.
        dropped = 0
        # Whether this slice's rows feed the zero-sum and the per-account
        # sum, computed once (`_accumulates`) rather than re-tested per row
        # against a posting pass that may not exist.
        accumulates = self._accumulates(basis, posting, planned)
        previous = None
        for row in rows_of(data, (DATA_ROW,)):
            txn_id = row.cells.get(txn_col)
            if not txn_id:
                # A `DataRow` with no TxnID is either QuickBooks' own
                # structural row (a blank or running-balance line), counted
                # and not guessed at, or a posting
                # it generated for the transaction above it (the cost-of-sale
                # pair of an inventory sale): an Account and an amount.
                # That one belongs to the preceding row's TxnID in rowNumber
                # order and joins its sums; with no preceding transaction in
                # the slice it is a reason, never a zero.
                if not posting_without_txn(row, account_col, signed):
                    self.counts["rows_without_txn"] += 1
                    continue
                if previous is None:
                    self.counts["rows_without_txn"] += 1
                    self.reasons["journal_posting_without_txn"] += 1
                    continue
                txn_id = previous
                self.counts["rows_attributed_to_previous_txn"] += 1
            else:
                previous = txn_id
                rows += 1
                self.counts["rows"] += 1
                self._note_txn(txn_id, posting)
                if type_col is not None:
                    self._note_label(txn_id, row.cells.get(type_col))
            if signed is None:
                continue
            if accumulates:
                # The rows that reached the amount step at all, which is the
                # denominator `journal_nothing_summed` weighs the sum
                # against: without it, "every row unparseable" and "no
                # Accrual Posting slice at all" both look like a clean zero.
                self.counts["balance_rows"] += 1
            value = self._row_amount(row, signed)
            if value is None:
                self.counts["rows_without_amount"] += 1
                continue
            if accumulates:
                self._net[txn_id] = self._net.get(txn_id, 0) + value
                self._net_rows[txn_id] += 1
                # The posting's value is in the per-TxnID sum above whatever
                # happens here -- the zero-sum check does not need an account.
                # `account_months` DOES, and it is the only input R2's
                # cumulative per-account sum is built from, so a posting that
                # cannot be attributed to an account is a figure missing from
                # that sum. Counting it is not enough: a count with no reader leaves the
                # sum short with no trail, and an operator meets an unexplained
                # `trial_balance_mismatch`, so it gets a reason.
                account = ("" if account_col is None
                           else (row.cells.get(account_col) or "")).strip()
                if account:
                    months = self.account_months[account]
                    months[to_date] = months.get(to_date, 0) + value
                else:
                    self.counts["rows_without_account"] += 1
                    dropped += 1
                    if len(self._accountless) < _MAX_FINDING_IDS:
                        self._accountless.add(txn_id)
            elif (basis == self.ACCRUAL
                    and posting == POSTING_PASSES[1]):
                self._net_nonposting[txn_id] = (
                    self._net_nonposting.get(txn_id, 0) + value)
        if dropped and account_col is None:
            # The sibling cause: the response carried no single
            # `Account` column, so EVERY posting of this slice is missing
            # from the per-account sum. Recorded per slice and by key,
            # because the cause is the slice's own shape and not one row's.
            self.counts["slices_without_account_column"] += 1
            if len(self._no_account_slices) < _MAX_NAMED_SLICES:
                self._no_account_slices.append(key)
        self.counts["read_slices"] += 1
        if not rows:
            self.counts["empty_slices"] += 1
        return True

    def _classified(self):
        """True when the posting classification really is in this evidence.

        Two sources, and the EVIDENCE comes first: a stored Journal slice
        whose own key names a pass carries the classification whatever the
        current plan does, because the element was sent for it. Only when no
        stored slice names one does the plan decide, and the plan's answer is
        "no" -- the element is refused for the Journal report type (3151).

        Deriving it from the slices rather than from a flag is what keeps a
        stored root readable whichever plan it was written under: a root that
        answered a question must not be reported as a root that could not be
        asked.
        """
        if any(self.pass_slices[name] for name in POSTING_PASSES):
            return True
        return bool(self.classification.get("available"))

    def _pass_names(self):
        """Which pass counters the section reports.

        A counter that cannot be non-zero is left out rather than printed as
        a 0, because a structural zero and a measured zero read the same.
        """
        structural = (list(POSTING_PASSES) + ["unknown"] if self._classified()
                      else [UNFILTERED_PASS, "unknown"])
        return tuple(structural + [
            name for name in POSTING_PASSES + (UNFILTERED_PASS,)
            if name not in structural and self.pass_slices[name]])

    def _posting(self, matched):
        """The posting classification, or why there is none.

        `not_applicable` is the honest answer and the whole point of this
        method: with `ReportPostingStatusFilter` refused for the Journal
        (3151) there is no posting/non-posting split to report, and reporting
        the four counters anyway would put `neither: <every matched
        transaction>` in the manifest -- a number that looks like a finding
        and is an artefact of a question nobody asked. No substitute is
        invented: a hand-written list of posting transaction types is exactly
        what the classification exists to avoid, and no `IncludeColumn` value
        carries a posting status, so there is nothing else in a Journal
        response to read one from.
        """
        if not self._classified():
            return {"status": NOT_APPLICABLE,
                    "reason": self.classification.get("reason"),
                    "code": self.classification.get("code")}
        nonposting_mask = 1 << POSTING_PASSES.index(POSTING_PASSES[1])
        posting_mask = 1 << POSTING_PASSES.index(POSTING_PASSES[0])
        return {
            "status": MEASURED,
            "posting_only": sum(1 for txn_id in matched
                                if self._passes[txn_id] == posting_mask),
            "nonposting_only": sum(
                1 for txn_id in matched
                if self._passes[txn_id] == nonposting_mask),
            "both": sum(1 for txn_id in matched
                        if self._passes[txn_id]
                        == (nonposting_mask | posting_mask)),
            "neither": sum(1 for txn_id in matched
                           if not self._passes[txn_id]),
        }

    def _accumulates(self, basis, posting, planned=True):
        """Whether this slice's rows feed the zero-sum and R2's account sums.

        The scope is argued in `_balance`: Accrual, the posting set, `DataRow`
        rows only. How the posting set is identified has three answers, kept
        apart on purpose:

          * a slice QuickBooks put in the **`Posting` pass** accumulates. Its
            key names the pass because `ReportPostingStatusFilter` was sent
            for it.
          * a slice in the **`NonPosting` pass** never accumulates, whatever
            else is true: a non-posting document has no GL postings, and
            summing it into the figures the TrialBalance is compared against
            would be a wrong sum rather than a missing one.
          * a slice in **no pass** accumulates only while the classification
            is unavailable AND the key is one the plan spells -- then it is
            the single unfiltered Journal, which is the whole posting set
            QuickBooks chose to render. A slice in no pass whose key no plan
            spells is a slice this code could not place
            (`journal_pass_unknown`), and guessing it into the sum is exactly
            the silent error that reason exists for.
        """
        if basis != self.ACCRUAL or not planned:
            return False
        if posting == POSTING_PASSES[0]:
            return True
        if posting in POSTING_PASSES:
            return False
        return not self.classification.get("available")

    def _unreadable(self, key, reason):
        self.reasons[reason] += 1
        if len(self.unreadable_slices) < _MAX_NAMED_SLICES:
            self.unreadable_slices.append(key)
        return False

    def _row_amount(self, row, signed):
        """One row's signed contribution, or None when a cell will not parse.

        A Journal slice carries every column QuickBooks accepted, so several
        of them are AMTTYPE (`OriginalAmount`, `PaidAmount`, `Aging`, ...).
        Only the `Debit`/`Credit` pair -- or a lone `Amount` column when
        QuickBooks returns neither -- is summed, because those are the two
        shapes a double-entry line can be rendered in.
        """
        total = decimal.Decimal(0)
        seen = False
        for col_id, sign in signed:
            text = row.cells.get(col_id)
            if text is None or blank_amount(text):
                # An absent cell and a legal empty `AMTTYPE` are the same
                # statement: this row has no figure in that column.
                continue
            value = parse_amount(text)
            if value is None:
                return None
            total += sign * value
            seen = True
        return total if seen else decimal.Decimal(0)

    def _note_txn(self, txn_id, posting):
        mask = self._passes.get(txn_id, 0)
        if posting in POSTING_PASSES:
            mask |= 1 << POSTING_PASSES.index(posting)
        self._passes[txn_id] = mask

    def _note_label(self, txn_id, label):
        if not isinstance(label, str) or not label.strip():
            return
        label = label.strip()
        current = self._labels.get(txn_id)
        if current is None:
            self._labels[txn_id] = label
        elif current != label:
            self._label_conflicts += 1

    def txn_ids(self):
        """Every TxnID any Journal slice named (`extract.posting_pass_check` compares against it)."""
        return frozenset(self._passes)

    # -- the verdict -----------------------------------------------------
    def result(self, extracted, findings=None):
        """The Journal section of the reconciliation.

        `extracted` is {TxnID: our own type name} -- the record side. The two
        directions are deliberately not symmetric, and the asymmetry is the
        honest reading of what each absence proves:

          * **A Journal `TxnID` no query returned fails the run.** QuickBooks
            names a transaction in its own ledger and we never read it; there
            is no innocent explanation, and this is the finding the whole
            cross-check exists for.
          * **An extracted `TxnID` in no Journal slice is reported, not
            failed.** It is not a failure because its innocent explanation is
            a fact about QuickBooks' own rendering: the Journal is a report,
            and which documents it renders is Intuit's choice, not a property
            of our extraction. Failing it would paint the file red for that
            choice -- the refused-versus-skipped mistake -- while the count
            reconciliation against the spike's own numbers already fails a run
            that lost records. The number is printed on every run, so a gap
            that grows shows up as a changed number. Its POSTING half fails:
            QuickBooks' own posting pass is compared against `txn_ids()` by
            `extract.posting_pass_check`.

            The posting classification would CLASSIFY that gap -- a
            transaction QuickBooks named in the NonPosting pass is a
            non-posting document -- but the element that makes the two passes
            is refused for the Journal report type (3151). Where the
            classification is unavailable the `posting` block says
            `not_applicable` with that reason instead of reporting four
            counters that would all read 0 with `neither` holding every
            matched transaction. A classification nobody made must not look
            like a classification that found nothing.

        `findings` is an optional callable taking (reason key, identifier)
        for the identifiers themselves: they are record content and go to a
        file in the extract root, never into the returned section.
        """
        emit = findings if callable(findings) else (lambda *_args: None)
        report_txns = set(self._passes)
        matched, journal_only = [], []
        for txn_id in report_txns:
            if txn_id in extracted:
                matched.append(txn_id)
            else:
                journal_only.append(txn_id)
                emit("journal_txn_not_extracted", txn_id)
        records_only = [txn_id for txn_id in extracted
                        if txn_id not in report_txns]
        for txn_id in records_only:
            emit("journal_txn_uncovered", txn_id)
        section = {
            "checked": True, "reason": None,
            "slices": {
                "seen": self.counts["slices"],
                "read": self.counts["read_slices"],
                "unreadable": self.counts["slices"]
                              - self.counts["read_slices"],
                "empty": self.counts["empty_slices"],
                "named": sorted(self.unreadable_slices),
                "without_account_column":
                    self.counts["slices_without_account_column"],
                "account_column_missing": sorted(self._no_account_slices),
            },
            "passes": {name: self.pass_slices[name]
                       for name in self._pass_names()},
            "rows": self.counts["rows"],
            "rows_without_txn": self.counts["rows_without_txn"],
            # TxnID-less postings summed with the preceding transaction.
            "rows_attributed_to_previous_txn":
                self.counts["rows_attributed_to_previous_txn"],
            "rows_without_amount": self.counts["rows_without_amount"],
            # Postings that reached the per-TxnID sum and not the
            # per-account one: the figure R2's cumulative sum is short by.
            "rows_without_account": self.counts["rows_without_account"],
            "report_txns": len(report_txns),
            "extracted_txns": len(extracted),
            "matched": len(matched),
            "journal_only": len(journal_only),
            "records_only": len(records_only),
            "posting": self._posting(matched),
            # Where the basis of each slice came from, so a reader of the
            # manifest sees whether the scope of the sums below rests on the
            # plan's own value or on the Journal being basis-free.
            "basis_source": {name: self.basis_slices[name]
                             for name in BASIS_SOURCES
                             if self.basis_slices[name]},
            # What QuickBooks' `ReportRet -> ReportBasis` echoed on each
            # slice, recorded and read by nothing.
            "basis_echoed": {name: self.basis_echoed[name]
                             for name in BASIS_ECHOES
                             if self.basis_echoed[name]},
        }
        section["by_report_type"] = self._by_report_type(extracted)
        section["by_record_type"] = self._by_record_type(extracted,
                                                         report_txns)
        mapping = derive_label_mapping(
            (self._labels[txn_id], extracted[txn_id]) for txn_id in matched
            if txn_id in self._labels)
        section["mapping"] = mapping
        section["unmapped_labels"] = unmapped_labels(
            collections.Counter(safe_label(label)
                                for label in self._labels.values()),
            mapping)
        section["label_conflicts"] = self._label_conflicts
        section["balance"] = self._balance(emit)
        reasons = dict(self.reasons)
        if (any(self.pass_slices[name] for name in POSTING_PASSES)
                and self.pass_slices[UNFILTERED_PASS]):
            reasons["journal_mixed_posting_shapes"] = 1
        # The same argument on the basis axis: a root holding both slices
        # whose own key states a basis and slices that had to read it back
        # from QuickBooks covers every period twice.
        if all(self.basis_slices[name] for name in BASIS_SOURCES):
            reasons["journal_mixed_basis_shapes"] = 1
        if journal_only:
            reasons["journal_txn_not_extracted"] = len(journal_only)
        if report_txns == set() and extracted:
            reasons["journal_no_txns"] = 1
        if extracted and not self._amount_columns_seen:
            reasons["journal_no_amount_columns"] = 1
        # An amount nobody could read is a hole in the zero-sum check,
        # and the vacuous case -- the columns were there, every value failed,
        # `self._net` stayed empty -- would otherwise report
        # `{"txns": 0, "unbalanced": 0}`, which reads exactly like a ledger
        # that balances.
        if self.counts["rows_without_amount"]:
            reasons["journal_amounts_unparseable"] = \
                self.counts["rows_without_amount"]
        if report_txns and not self._net:
            reasons["journal_nothing_summed"] = 1
        # A dropped posting has a reason, and the transactions it happened on go
        # to the findings file so the TrialBalance mismatch it causes is
        # diagnosable.
        if self.counts["rows_without_account"]:
            reasons["journal_row_without_account"] = \
                self.counts["rows_without_account"]
            for txn_id in sorted(self._accountless):
                emit("journal_row_without_account", txn_id)
        if self.counts["slices_without_account_column"]:
            reasons["journal_no_account_column"] = \
                self.counts["slices_without_account_column"]
        if section["balance"]["unbalanced"]:
            reasons["journal_unbalanced"] = section["balance"]["unbalanced"]
        section["reasons"] = _reason_list(reasons)
        return section

    def _by_report_type(self, extracted):
        """Per-`TxnType` counts on the REPORT side, in QuickBooks' own labels.

        Counted per transaction, not per row: a Journal renders one row per
        split, and "how many transactions of this kind did QuickBooks name" is
        the figure that compares with a record count.
        """
        seen, matched, unsafe = (collections.Counter(), collections.Counter(),
                                 collections.Counter())
        for txn_id, label in self._labels.items():
            key = safe_label(label)
            if key == UNSAFE_LABEL:
                unsafe[key] += 1
            seen[key] += 1
            if txn_id in extracted:
                matched[key] += 1
        missing = sum(1 for txn_id in self._passes if txn_id not in self._labels)
        out = [{"label": label, "txns": count, "matched": matched[label]}
               for label, count in sorted(seen.items())]
        if missing:
            out.append({"label": None, "txns": missing, "matched": None})
        return out

    def _by_record_type(self, extracted, report_txns):
        """Per-type counts on the RECORD side, in our own type names."""
        seen, named = collections.Counter(), collections.Counter()
        for txn_id, type_name in extracted.items():
            seen[type_name] += 1
            if txn_id in report_txns:
                named[type_name] += 1
        return [{"type": name, "txns": count, "in_journal": named[name]}
                for name, count in sorted(seen.items())]

    def _balance(self, emit):
        """Journal lines sum to zero per `TxnID`.

        The scope is stated in the result and enforced here rather than
        argued: **Accrual basis, the posting set, `DataRow` rows only**.
        `AuditTrail` is a different report type and never reaches this class;
        the Cash-basis Journal is skipped because it reallocates across
        periods and need not balance per transaction; `SubtotalRow` and
        `TotalRow` are excluded because adding a subtotal to its own rows
        would double-count them.

        What "the posting set" means is `_accumulates`, and it has two forms:
        the `Posting` pass where a stored slice carries one, and the single
        unfiltered Journal -- i.e. whatever QuickBooks' own default renders --
        where none does. The `pass` field of the returned block says which, so
        a reader never has to infer the scope of the sum from the code.

        The NonPosting pass is reported **beside** the verdict rather than
        inside it: a non-posting document has no GL postings at all, so
        requiring its rendered rows to sum to zero would assert an unmeasured
        property of QuickBooks' rendering. Without the pass there is nothing
        to put there, and the two counters are reported as `not_applicable`
        rather than as a pair of zeros -- a zero that means "we never asked"
        must not look like a zero that means "nothing was wrong".
        """
        unbalanced = 0
        for txn_id, total in self._net.items():
            if abs(total) >= TOLERANCE:
                unbalanced += 1
                emit("journal_unbalanced", txn_id)
        available = self._classified()
        out = {
            "basis": self.ACCRUAL,
            "pass": POSTING_PASSES[0] if available else UNFILTERED_PASS,
            "rows": "DataRow",
            # The denominator, so "0 transactions summed" is visible next to
            # "0 unbalanced" instead of having to be inferred from it.
            "rows_summed": self.counts["balance_rows"],
            "txns": len(self._net), "balanced": len(self._net) - unbalanced,
            "unbalanced": unbalanced,
            "single_row_txns": sum(1 for count in self._net_rows.values()
                                   if count < 2),
            "nonposting": MEASURED if available else NOT_APPLICABLE,
        }
        if available:
            out["nonposting_txns"] = len(self._net_nonposting)
            out["nonposting_unbalanced"] = sum(
                1 for total in self._net_nonposting.values()
                if abs(total) >= TOLERANCE)
        return out


# At most this many slice keys are named in the manifest. A key is ours (the
# plan's own), not record content, but thousands of them in a section a human
# reads is a section nobody reads; the count beside them is the complete fact.
_MAX_NAMED_SLICES = 20
# At most this many identifiers are collected for the findings file from one
# accumulator. The file has its own cap in `extract.py`; this one keeps the
# in-memory set bounded on a company file where the condition is systematic.
_MAX_FINDING_IDS = 5000
# The same bound for the derived mapping and the unmapped labels: QuickBooks
# has a few dozen transaction kinds, and a list that can grow without bound
# is a manifest a response decides the size of.
_MAX_LABELS = 60


def _reason_list(counted):
    """[{"reason": key, "count": n}] over a reason counter, keys only."""
    return [{"reason": key, "count": int(count)}
            for key, count in sorted(counted.items())
            if key in CROSSCHECK_REASONS and count]


def derive_label_mapping(pairs):
    """The label->type mapping, DERIVED from matched (label, type) pairs.

    R3's rule, and the one thing in this module that must never become an
    input: every matched `TxnID` gives one of QuickBooks' display labels
    paired with the type name of the file we read that record from, and the
    majority over those pairs is the mapping. It is reported so a human can
    group the two per-`TxnType` tables by eye, and nothing in the cross-check
    reads it -- which is exactly why a test can rename every label to nonsense
    and still match every transaction.

    Returns [{"label", "type", "support", "conflicts"}]; the labels no pair
    could be built for are `unmapped_labels()`.
    """
    tally = collections.defaultdict(collections.Counter)
    for label, type_name in pairs:
        tally[safe_label(label)][type_name] += 1
    mapping = []
    for label in sorted(tally)[:_MAX_LABELS]:
        counts = tally[label]
        type_name, support = counts.most_common(1)[0]
        mapping.append({"label": label, "type": type_name,
                        "support": int(support),
                        "conflicts": int(sum(counts.values()) - support)})
    return mapping


def unmapped_labels(all_labels, mapping):
    """Labels with no derived type, with their transaction counts.

    An unmappable label is REPORTED and is not a failure (R3): it means every
    transaction QuickBooks rendered under that label is one we did not match,
    and the `TxnID` direction above has already said so in the currency that
    matters.
    """
    mapped = {item["label"] for item in mapping}
    return [{"label": label, "txns": int(count)}
            for label, count in sorted(all_labels.items())
            if label not in mapped][:_MAX_LABELS]


# ---------------------------------------------------------------------------
# R2: cumulative detail postings versus QuickBooks' own TrialBalance
# ---------------------------------------------------------------------------

class TrialBalanceCheck:
    """QuickBooks' TrialBalance against the cumulative detail postings.

    **The form implemented is R2's cumulative one, with QuickBooks' virtual
    year-end close applied**, and the result says so:
    per account, the detail postings a slice's figure stands for are summed
    and compared with that slice's own figure. Which postings that is
    follows from the account's extracted `AccountType` (`WINDOWS`):

      * a balance-sheet account: every posting through the slice's end;
      * an income-statement account (`PROFIT_AND_LOSS_ACCOUNT_TYPES`): its
        postings inside the fiscal year containing the slice's end -- the
        fiscal year's first month is the grid's own (`grid_start`);
      * the retained-earnings account: its own postings through the end,
        plus the net of every income-statement posting before that fiscal
        year began, signed as the TrialBalance presents it (debit positive,
        so a year's profit is negative and makes the credit balance grow).

    No posting carries the close, which is why a plain cumulative sum would
    fail every complete run: income-statement accounts and retained earnings
    would never agree. The retained-earnings account is the one whose
    `SpecialAccountType` says so; with none, it is derived as the equity
    account whose figure matches only with the close added, and more than
    one such account is `trial_balance_close_ambiguous`.

    Three things are deliberately not compared, each with its reason in the
    result: a Cash-basis slice (the detail side summed here is Accrual), a
    slice whose column grain is not one amount per account (the
    `SummarizeColumnsBy Month` variant has twelve), and an account whose name
    neither side can resolve to an extracted `Account` record.
    """

    FORM = "cumulative"
    ACCRUAL = JournalCrossCheck.ACCRUAL
    CASH = "Cash"

    def __init__(self, accounts, account_months, basis=None,
                 account_types=None):
        # The basis this check compares: Accrual (R2, the Journal's postings)
        # or Cash (R2-Cash, the Cash-basis GeneralLedger's). A slice on the
        # other basis is skipped, and a Cash check reports its reasons with
        # the `cash_` prefix so a failure names the basis that disagreed.
        self.basis = self.ACCRUAL if basis is None else basis
        if self.basis not in (self.ACCRUAL, self.CASH):
            raise ValueError("not a basis this check compares")
        # {normalised name: account key}, built from json/Account.ndjson:
        # both `Name` and `FullName` resolve, so the comparison does not
        # depend on which of the two QuickBooks renders on which report.
        self.accounts = accounts
        # {resolved account key: {slice end date: net}} for the detail side,
        # and the same for the names the `Account` records could not resolve
        # -- kept apart rather than merged, because an unresolved name is a
        # hole in the comparison and must be countable as one.
        self.months = {}
        self.unresolved = {}
        for name, months in (account_months or {}).items():
            key = self.resolve(name)
            target = (self.months.setdefault(key, {}) if key is not None
                      else self.unresolved.setdefault(name, {}))
            for end, value in months.items():
                target[end] = target.get(end, 0) + value
        self.counts = collections.Counter()
        self.reasons = collections.Counter()
        self.windows = collections.Counter()
        self._chosen = {}
        self._slices = 0
        # {account key: (AccountType, SpecialAccountType)} from the extracted
        # `Account` records (`account_types()`); the class of each account
        # decides its window. An account with no readable type is treated
        # as a balance-sheet account and counted as `unclassified`.
        types = account_types or {}
        self.profit_and_loss = frozenset(
            key for key, (kind, _special) in types.items()
            if kind in PROFIT_AND_LOSS_ACCOUNT_TYPES)
        special = [key for key, (_kind, special) in types.items()
                   if special == RETAINED_EARNINGS_SPECIAL_TYPE]
        if len(special) == 1:
            self.close_source = CLOSE_SOURCES[0]
            self.close_candidates = frozenset(special)
        else:
            # No (or no single) account QuickBooks marks as retained
            # earnings: every equity account may carry the close, and the
            # figures decide which one does.
            self.close_source = None
            self.close_candidates = frozenset(
                key for key, (kind, _special) in types.items()
                if kind == EQUITY_ACCOUNT_TYPE)
        self.classes = collections.Counter(
            "unclassified" if not kind
            else "retained_earnings" if self.close_source
            and key in self.close_candidates
            else "profit_and_loss" if key in self.profit_and_loss
            else "balance_sheet"
            for key, (kind, _special) in types.items())
        # The equity accounts that matched ONLY with the close added, in
        # derived mode (the denominator of `trial_balance_close_ambiguous`).
        self._closed = set()

    def resolve(self, name):
        """One rendered account name as an extracted account's key, or None.

        The join goes through our own `Account` records rather than through
        string equality between two reports: a TrialBalance row names the
        account one way and a Journal row may name it another (leaf `Name`
        versus `FullName`), and both are fields of the records we extracted.
        A leaf name that two accounts share is ambiguous and resolves to
        None -- counted, never guessed.
        """
        if not isinstance(name, str):
            return None
        return self.accounts.get(name.strip().casefold())

    def add_slice(self, key, payload, basis=None, from_date=None,
                  to_date=None, grid_start=None, emit=None):
        """One stored TrialBalance slice, compared account by account."""
        self._slices += 1
        if basis != self.basis:
            self.counts["skipped_basis"] += 1
            return False
        data = report_data(payload)
        if data is None:
            self.counts["unreadable"] += 1
            self.reasons["trial_balance_columns"] += 1
            return False
        columns = columns_of(data)
        amounts = amount_ids(columns)
        if len(amounts) not in (1, 2):
            # Not one figure per account: the monthly-column variant of the
            # same report. A different comparison, deliberately not made here.
            self.counts["skipped_column_grain"] += 1
            return False
        rows = [row for row in rows_of(data, (DATA_ROW,))]
        figures, unresolved = {}, 0
        for row in rows:
            name = row.label
            if name is None:
                for col_id, (col_type, data_type) in columns.items():
                    if data_type != AMOUNT_DATA_TYPE and col_id in row.cells:
                        name = row.cells[col_id]
                        break
            account = self.resolve(name)
            # A legal empty `AMTTYPE` is "no figure in that column", which is
            # the same statement as an absent cell; anything else that will
            # not parse is a hole and the row is NOT compared.
            cells = [(col_id, parse_amount(row.cells[col_id]))
                     for col_id in amounts
                     if col_id in row.cells
                     and not blank_amount(row.cells[col_id])]
            if any(value is None for _col, value in cells):
                self.counts["unparseable_rows"] += 1
                self.reasons["trial_balance_unparseable_amounts"] += 1
                continue
            if not cells:
                continue
            if account is None:
                if any(abs(value) >= TOLERANCE for _col, value in cells):
                    unresolved += 1
                continue
            figures.setdefault(account, []).extend(cells)
        if unresolved:
            self.counts["unresolved_accounts"] += unresolved
            self.reasons["trial_balance_accounts_unmatched"] += unresolved
        if not figures:
            # Nothing in this slice to compare. On its own that is not a
            # complaint -- a TrialBalance over a period with no postings
            # legitimately renders no account row -- but it must not count as
            # a compared slice either, or `compared_slices` would stand in for
            # "something was actually checked". The
            # aggregate guard in `result()` is what fires when NO slice
            # produced a figure.
            self.counts["slices_without_figures"] += 1
            return False
        signs = self._signs(columns, amounts, figures, from_date, to_date,
                            grid_start)
        if signs is None:
            self.reasons["trial_balance_sign_ambiguous"] += 1
            self.counts["sign_ambiguous"] += 1
            return False
        signs, how = signs
        self.counts["signs_" + how] += 1
        self.counts["compared_slices"] += 1
        for account, cells in figures.items():
            reported = sum(signs[col_id] * value for col_id, value in cells)
            window = self._window(account, reported, from_date, to_date,
                                  grid_start)
            if window is None:
                self.counts["mismatched"] += 1
                self.reasons["trial_balance_mismatch"] += 1
                if emit:
                    emit(self._reason("trial_balance_mismatch"),
                         "%s @ %s" % (account, to_date))
                continue
            self.counts["matched"] += 1
            self.windows[window] += 1
            expected = self._expected(account, from_date, to_date,
                                      grid_start)
            if len(expected) < 2 or abs(expected[0][1] - expected[1][1]) \
                    < TOLERANCE:
                # One window, or two that give the same sum (no close owed
                # yet): nothing here says which form the account obeys.
                continue
            if self.close_source is None and window == WINDOWS[2]:
                self._closed.add(account)
            # Derived mode only: an equity account that matched its plain
            # balance where the close was owed and the close elsewhere obeys
            # neither form.
            previous = self._chosen.setdefault(account, window)
            if previous != window:
                self.counts["inconsistent_window"] += 1
                self.reasons["trial_balance_inconsistent_window"] += 1
        return True

    # -- the windows -----------------------------------------------------
    def _sum(self, account, start, end, before=None):
        """The account's postings with `start <= slice end <= end` (and,
        given `before`, slice end < `before`). Dates are ISO strings."""
        months = self.months.get(account) or {}
        total = decimal.Decimal(0)
        for slice_end, value in months.items():
            if not isinstance(slice_end, str):
                continue
            if end is not None and slice_end > end:
                continue
            if before is not None and slice_end >= before:
                continue
            if start is not None and slice_end < start:
                continue
            total += value
        return total

    @staticmethod
    def fiscal_year_start(to_date, grid_start, from_date=None):
        """The first day of the fiscal year containing `to_date`, as ISO.

        The fiscal year's first month is the grid's own (`grid_start` is the
        first day of the grid's first fiscal year, `report_plan.grid.from`);
        without a grid, the slice's own `from_date` stands in. None when
        neither is a date: the fiscal year is then not known, and an
        income-statement account is summed from the grid's start.
        """
        anchor = grid_start or from_date
        if not (isinstance(to_date, str) and isinstance(anchor, str)
                and len(to_date) >= 7 and len(anchor) >= 7):
            return None
        try:
            month = int(anchor[5:7])
            year, end_month = int(to_date[:4]), int(to_date[5:7])
        except ValueError:
            return None
        if not 1 <= month <= 12:
            return None
        if end_month < month:
            year -= 1
        return "%04d-%02d-01" % (year, month)

    def _close(self, grid_start, fy_start):
        """The net of every income-statement posting before `fy_start`:
        what QuickBooks' virtual close has moved into retained earnings."""
        if fy_start is None:
            return decimal.Decimal(0)
        return sum((self._sum(account, grid_start, None, before=fy_start)
                    for account in self.profit_and_loss),
                   decimal.Decimal(0))

    def _expected(self, account, from_date, to_date, grid_start):
        """[(window, expected figure), ...] this account may obey, in order.

        One window for every account whose class says which (balance sheet,
        income statement, the retained-earnings account named by its
        `SpecialAccountType`); two -- its plain balance, then with the close
        -- for an equity account while no account is so named.
        """
        cumulative = self._sum(account, grid_start, to_date)
        if account in self.profit_and_loss:
            fy_start = self.fiscal_year_start(to_date, grid_start, from_date)
            return [(WINDOWS[1], self._sum(account, fy_start or grid_start,
                                           to_date))]
        if account not in self.close_candidates:
            return [(WINDOWS[0], cumulative)]
        closed = cumulative + self._close(
            grid_start, self.fiscal_year_start(to_date, grid_start,
                                               from_date))
        if self.close_source is not None:
            return [(WINDOWS[2], closed)]
        return [(WINDOWS[0], cumulative), (WINDOWS[2], closed)]

    def _window(self, account, reported, from_date, to_date, grid_start):
        """Which window this account's figure obeys, or None (a mismatch).

        When two windows give the same sum the first is reported."""
        for window, expected in self._expected(account, from_date, to_date,
                                               grid_start):
            if abs(expected - reported) < TOLERANCE:
                return window
        return None

    def _signs(self, columns, amounts, figures, from_date, to_date,
               grid_start):
        """{colID: +1 | -1} for the slice's amount columns, and how it was got.

        Three cases, in order of how much they rest on:

          1. **one amount column** -- the figure is signed as it stands;
          2. **two, typed `Debit` and `Credit` by the schema's own `ColType`
             enumeration** -- the signs are a schema fact;
          3. **two, typed anything else** -- which is what a
             TrialBalance does (both columns come back `ColType=Amount`, and
             only `ColTitle/@value`, QuickBooks' rendered text, says which is
             which). The assignment is then DERIVED: of the two possible ones,
             the one that makes more accounts agree with the detail postings
             wins, and it is reported. One bit of freedom against one
             constraint per account, which is why a wrong extraction cannot
             hide behind it -- and why the alternative, hand-matching the
             English words "Debit" and "Credit", is exactly the kind of table
             R3 exists to avoid.
        """
        if len(amounts) == 1:
            return {amounts[0]: 1}, "single"
        first, second = amounts
        types = (columns[first][0], columns[second][0])
        if types == (DEBIT_COLUMN, CREDIT_COLUMN):
            return {first: 1, second: -1}, "schema"
        if types == (CREDIT_COLUMN, DEBIT_COLUMN):
            return {first: -1, second: 1}, "schema"
        best, best_score = None, -1
        for signs in ({first: 1, second: -1}, {first: -1, second: 1}):
            score = 0
            for account, cells in figures.items():
                reported = sum(signs[col_id] * value
                               for col_id, value in cells)
                if self._window(account, reported, from_date, to_date,
                                grid_start) is not None:
                    score += 1
            if score > best_score:
                best, best_score = signs, score
        if best_score <= 0:
            return None
        return best, "derived"

    def _reason(self, key):
        return (CASH_REASON_PREFIX + key if self.basis == self.CASH
                else key)

    # -- the verdict -----------------------------------------------------
    def result(self):
        detail_accounts = sum(
            1 for months in self.months.values()
            if any(abs(value) >= TOLERANCE for value in months.values()))
        unresolved_detail = sum(
            1 for months in self.unresolved.values()
            if any(abs(value) >= TOLERANCE for value in months.values()))
        reasons = dict(self.reasons)
        if unresolved_detail:
            reasons["trial_balance_accounts_unmatched"] = (
                reasons.get("trial_balance_accounts_unmatched", 0)
                + unresolved_detail)
        # The guard reads the number of account figures actually COMPARED, not
        # the number of slices the code walked: a slice whose only row would not
        # parse must not count as `compared` and leave `checked: true, reason:
        # null, compared: 0` -- a comparison of nothing, reading exactly like a
        # clean one.
        compared = self.counts["matched"] + self.counts["mismatched"]
        not_checked = None
        if not self._slices:
            reasons["trial_balance_missing"] = 1
            not_checked = "no_trial_balance_slices"
        elif not self.months:
            reasons["trial_balance_no_detail"] = 1
            not_checked = "no_detail_postings"
        elif not compared:
            if self.counts["compared_slices"] or self.counts["unparseable_rows"]:
                reasons.setdefault("trial_balance_nothing_compared", 1)
                not_checked = "nothing_compared"
            else:
                reasons.setdefault("trial_balance_columns", 1)
                not_checked = "no_comparable_slice"
        # Which account carries QuickBooks' year-end close, and how that was
        # established: its `SpecialAccountType`, else derived from the
        # figures (the one equity account that matched only with the close
        # added), else none -- and two derived ones are a failure, because
        # the close then explains a figure that may be something else.
        if self.close_source is not None:
            close = {"source": self.close_source,
                     "accounts": len(self.close_candidates)}
        else:
            close = {"source": CLOSE_SOURCES[1] if self._closed
                     else CLOSE_SOURCES[2], "accounts": len(self._closed)}
            if len(self._closed) > 1:
                reasons["trial_balance_close_ambiguous"] = len(self._closed)
        reasons = {self._reason(key): count for key, count in reasons.items()}
        return {
            "checked": not not_checked, "reason": not_checked,
            "form": self.FORM, "basis": self.basis,
            "slices": {
                "seen": self._slices,
                "compared": self.counts["compared_slices"],
                "skipped_basis": self.counts["skipped_basis"],
                "skipped_column_grain": self.counts["skipped_column_grain"],
                "without_figures": self.counts["slices_without_figures"],
                "unreadable": self.counts["unreadable"],
                "sign_ambiguous": self.counts["sign_ambiguous"],
            },
            "signs": {name: self.counts["signs_" + name]
                      for name in ("single", "schema", "derived")},
            "accounts": {
                "detail": detail_accounts,
                "unresolved_detail": unresolved_detail,
                "unresolved_reported": self.counts["unresolved_accounts"],
                # How the extracted accounts were classified for the close.
                "classes": {name: self.classes[name] for name in (
                    "balance_sheet", "profit_and_loss", "retained_earnings",
                    "unclassified")},
            },
            "close": close,
            "compared": self.counts["matched"] + self.counts["mismatched"],
            "matched": self.counts["matched"],
            "mismatched": self.counts["mismatched"],
            "unparseable_rows": self.counts["unparseable_rows"],
            "window": {name: self.windows[name] for name in WINDOWS},
            "inconsistent_window": self.counts["inconsistent_window"],
            "reasons": _reason_list(reasons),
        }


class CashLedger:
    """R2-Cash's detail side: the Cash-basis GeneralLedger, summed per account.

    The Journal is basis-free (QuickBooks refuses `ReportBasis` for it, 3151)
    and every Journal proof is Accrual, so QuickBooks' cash-basis allocation
    -- which part of a payment made which income, on which date -- is a
    figure only the Cash GeneralLedger carries. This class reads it the way
    `JournalCrossCheck` reads the Journal: a posting is a `DataRow` with a
    `TxnID`, or one without a TxnID that carries an Account and an amount
    (`posting_without_txn`: the allocation lines of the
    transaction above it); a row with no Account -- a section row, the
    beginning balance -- or a blank is QuickBooks' own structural line;
    each is signed by the `Debit`/`Credit` pair or a
    lone `Amount`, attributed by the `Account` column, and accumulated per
    slice end date so `TrialBalanceCheck(basis="Cash")` can sum it through
    any date. A posting it cannot read is a reason, never a zero.
    """

    CASH = TrialBalanceCheck.CASH

    def __init__(self):
        self.account_months = collections.defaultdict(dict)
        self.counts = collections.Counter()
        self.reasons = collections.Counter()
        self.unreadable_slices = []
        self._amount_columns_seen = False

    def add_slice(self, key, payload, basis=None, to_date=None,
                  planned=True):
        """One stored GeneralLedger slice. True when its rows were summed.

        `basis` is the plan's own (the key states it); a slice planned at
        another basis is not this check's and is only counted. A slice
        planned at Cash that QuickBooks reports on another basis is a
        reason: summing it would compare the wrong figures.

        `planned` is whether the slice's key (its planned key, for a
        sub-slice) is one the plan spells (the Journal's
        rule). A root resumed under another plan keeps the old plan's `done`
        lines beside the new ones -- months beside quarters -- and summing
        both counts every posting twice, which fails R2-Cash falsely. Such a
        slice is only counted (`skipped_unplanned`).
        """
        self.counts["slices"] += 1
        if not planned:
            self.counts["skipped_unplanned"] += 1
            return False
        if basis != self.CASH:
            self.counts["skipped_basis"] += 1
            return False
        reported = reported_basis(payload)
        if reported is not None and reported != self.CASH:
            self.reasons["cash_ledger_basis_not_cash"] += 1
            return False
        data = report_data(payload)
        if data is None:
            return self._unreadable(key)
        columns = columns_of(data)
        txn_ids = ids_of(columns, TXN_ID_COLUMN)
        if len(txn_ids) != 1:
            return self._unreadable(key)
        txn_col = txn_ids[0]
        account_ids = ids_of(columns, ACCOUNT_COLUMN)
        account_col = account_ids[0] if len(account_ids) == 1 else None
        debit, credit = (ids_of(columns, DEBIT_COLUMN),
                         ids_of(columns, CREDIT_COLUMN))
        amount = ids_of(columns, AMOUNT_COLUMN)
        signed = None
        if len(debit) == 1 and len(credit) == 1:
            signed = ((debit[0], 1), (credit[0], -1))
        elif len(amount) == 1:
            signed = ((amount[0], 1),)
        if signed is not None:
            self._amount_columns_seen = True
        dropped = 0
        previous = False
        for row in rows_of(data, (DATA_ROW,)):
            if not row.cells.get(txn_col):
                # The Journal's rule: a TxnID-less row
                # with an Account and an amount is a posting of the
                # transaction above it (the cash-basis AR/AP/COGS/inventory
                # allocation lines) and is summed per account; a row without
                # an Account cell -- a section row, the retained-earnings
                # balance-forward among them -- stays out and is counted.
                if not posting_without_txn(row, account_col, signed):
                    self.counts["rows_without_txn"] += 1
                    continue
                if not previous:
                    self.counts["rows_without_txn"] += 1
                    self.reasons["cash_ledger_posting_without_txn"] += 1
                    continue
                self.counts["rows_attributed_to_previous_txn"] += 1
            else:
                previous = True
                self.counts["rows"] += 1
            if signed is None:
                continue
            value = _signed_amount(row, signed)
            if value is None:
                self.counts["rows_without_amount"] += 1
                continue
            account = ("" if account_col is None
                       else (row.cells.get(account_col) or "")).strip()
            if not account:
                self.counts["rows_without_account"] += 1
                dropped += 1
                continue
            months = self.account_months[account]
            months[to_date] = months.get(to_date, 0) + value
            self.counts["summed_rows"] += 1
        if dropped and account_col is None:
            self.counts["slices_without_account_column"] += 1
        self.counts["read_slices"] += 1
        return True

    def _unreadable(self, key):
        self.reasons["cash_ledger_slice_unreadable"] += 1
        if len(self.unreadable_slices) < _MAX_NAMED_SLICES:
            self.unreadable_slices.append(key)
        return False

    def section(self):
        """The ledger block of the R2-Cash section: counts and reason keys."""
        reasons = dict(self.reasons)
        if self.counts["read_slices"] and not self._amount_columns_seen:
            reasons["cash_ledger_no_amount_columns"] = 1
        for name in ("amounts_unparseable", "row_without_account",
                     "no_account_column"):
            count = self.counts[{
                "amounts_unparseable": "rows_without_amount",
                "row_without_account": "rows_without_account",
                "no_account_column": "slices_without_account_column"}[name]]
            if count:
                reasons["cash_ledger_" + name] = count
        return {
            "slices": {"seen": self.counts["slices"],
                       "read": self.counts["read_slices"],
                       "skipped_basis": self.counts["skipped_basis"],
                       "skipped_unplanned": self.counts["skipped_unplanned"],
                       "named": sorted(self.unreadable_slices)},
            "rows": self.counts["rows"],
            "rows_summed": self.counts["summed_rows"],
            "rows_without_txn": self.counts["rows_without_txn"],
            "rows_attributed_to_previous_txn":
                self.counts["rows_attributed_to_previous_txn"],
            "rows_without_amount": self.counts["rows_without_amount"],
            "rows_without_account": self.counts["rows_without_account"],
        }, reasons


def posting_without_txn(row, account_col, signed):
    """True for a DataRow without TxnID that IS a posting: a non-empty
    `Account` cell and a non-blank Debit/Credit/Amount.

    Measured on the Rock Castle sample: the Journal's 146 TxnID-less rows
    are QuickBooks' generated cost-of-sale lines (73 COGS debits, 73
    inventory credits), each right after its Invoice/Bill row in rowNumber
    order; the Cash GeneralLedger's 549 such rows are its AR, AP, COGS and
    inventory allocation lines. They belong to the transaction of the
    preceding row. A row without an Account cell -- a `rowType="account"`
    section row, the retained-earnings balance-forward with its Debit/Credit
    among them -- is not one: counting it would count the close twice."""
    if account_col is None or not signed:
        return False
    if not (row.cells.get(account_col) or "").strip():
        return False
    return any(col_id in row.cells and not blank_amount(row.cells[col_id])
               for col_id, _sign in signed)


def _signed_amount(row, signed):
    """One row's signed value over the given (colID, sign) pairs, or None
    when a non-blank cell will not parse (the Journal's rule)."""
    total = decimal.Decimal(0)
    for col_id, sign in signed:
        text = row.cells.get(col_id)
        if text is None or blank_amount(text):
            continue
        value = parse_amount(text)
        if value is None:
            return None
        total += sign * value
    return total


# How QuickBooks renders an account that carries an `AccountNumber` on a
# report (observed on the Rock Castle sample, shapes
# only): `<number> · <name>` per segment, the segments joined by `:` --
# `<n> · <Parent>:<n> · <Child>` for a sub-account -- where the records'
# `FullName` is `<Parent>:<Child>`. On a file where most accounts carry a
# number, every R2 / R2-Cash account would be unresolved. The separator is a
# middle dot between two spaces.
ACCOUNT_NUMBER_SEPARATOR = " \u00b7 "


def account_index(records):
    """{normalised name: account key} over extracted `Account` records.

    Both `FullName` and the leaf `Name` resolve to the same key, so a report
    that renders one and a report that renders the other meet. A leaf name
    two accounts share resolves to nothing: it is ambiguous, and an ambiguous
    join that silently picks one would compare the wrong account's postings.

    An account with an `AccountNumber` also resolves under QuickBooks' own
    numbered rendering (`ACCOUNT_NUMBER_SEPARATOR`), built from the records
    alone: its leaf `<number> · <Name>` and its full label, each segment the
    numbered leaf of that segment's own account, walked up `ParentRef`.
    A parent the records do not hold leaves the full
    numbered label unbuilt rather than guessed. Nothing is stripped from a
    rendered label: the label must equal one the records spell.
    """
    rows = {}
    for record in records:
        data = record.get("data") if isinstance(record, dict) else None
        data = data if isinstance(data, dict) else {}
        key = data.get("ListID")
        if isinstance(key, str) and key:
            rows[key] = data

    def leaf(data):
        name = data.get("Name")
        if not isinstance(name, str) or not name.strip():
            return None
        number = data.get("AccountNumber")
        if isinstance(number, str) and number.strip():
            return number.strip() + ACCOUNT_NUMBER_SEPARATOR + name.strip()
        return name.strip()

    def numbered_full(key, seen=()):
        data = rows.get(key)
        if data is None or key in seen:
            return None
        own = leaf(data)
        parent = data.get("ParentRef")
        parent = parent.get("ListID") if isinstance(parent, dict) else None
        if own is None or parent is None:
            return own
        above = numbered_full(parent, seen + (key,))
        return None if above is None else above + ":" + own

    index, ambiguous = {}, set()
    for key, data in rows.items():
        names = [data.get("FullName"), data.get("Name"), leaf(data)]
        # The full numbered label of EVERY
        # account -- an unnumbered child under a numbered parent renders
        # `1000 · Checking:Petty`. Equal to `FullName` when no segment is
        # numbered, which then adds nothing.
        names.append(numbered_full(key))
        for value in names:
            if not isinstance(value, str) or not value.strip():
                continue
            name = value.strip().casefold()
            if index.get(name, key) != key:
                ambiguous.add(name)
            index.setdefault(name, key)
    for name in ambiguous:
        index.pop(name, None)
    return index, len(ambiguous)


def account_types(records):
    """{account key: (AccountType, SpecialAccountType)} over extracted
    `Account` records -- schema enumeration values read from each record, or
    None where the record carries none. `TrialBalanceCheck` classifies every
    account for QuickBooks' year-end close from this, never from a list."""
    out = {}
    for record in records:
        data = record.get("data") if isinstance(record, dict) else None
        data = data if isinstance(data, dict) else {}
        key = data.get("ListID")
        if not isinstance(key, str) or not key:
            continue
        kind, special = data.get("AccountType"), data.get(
            "SpecialAccountType")
        out[key] = (kind if isinstance(kind, str) and kind else None,
                    special if isinstance(special, str) and special
                    else None)
    return out
