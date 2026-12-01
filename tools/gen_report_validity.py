#!/usr/bin/env python3
"""Generate `src/ledgerferry/data/report-documented-validity.txt` from Intuit's ProGuide.

Why this exists
---------------
`src/ledgerferry/data/report-child-validity.txt` is what QuickBooks ANSWERED on one company
file. This is the other half: what Intuit DOCUMENTS, per report type, about
which request options are valid -- the ProGuide's chapter 9 tables "Valid
Request Options for Individual Report Types" (Tables 9-11 to 9-19, pages
115-124 of the QBSDK 18.0 `QBSDK_ProGuide.pdf`), plus page 106's rule that a
Balance Sheet budget report takes BudgetCriterion `Accounts` only. It is
product knowledge: identical for every company file at this SDK version, which
is why it ships with the tool.

It is a TRANSCRIPTION, nothing more. Every row is one cell of one table, with
its table number, its page, the report type (or ColType) the row names, the
column heading and the cell's own text (`-` for an empty cell). What a cell
MEANS -- `no` is an invalid option, `Required` a required one, `None` in Table
9-14 "the report doesn't use the setting" -- is decided in `reports.py`
(`documented_rules`), next to the page that says so, because an
interpretation belongs where a reviewer reads the code that acts on it.

How it reads the PDF
--------------------
`extract_text()` is too lossy for these tables: Table 9-18's rows come out as
`XNonZeroActiveOnlyFiscalYearX`, and a row with four X's under five headings
cannot say which heading it skipped. So the generator interprets the page's
content stream itself: it tracks the text matrix through `BT`/`Tm`/`Td`/`TD`/
`T*` and advances it glyph by glyph with each font's own `/Widths`, `Tc` and
`Tw` (Intuit's tables position some cells with a large `Tc` and compensating
kerning rather than with `Td`), and starts a new cell wherever the gap between
one glyph's end and the next glyph's start is wider than `CELL_GAP` points.
A cell then has an x and a y, and is assigned to the column whose heading
starts at or left of it.

Proving the parse
-----------------
Nothing is accepted on faith:
  * every table's caption must be on its page in `extract_text()`'s output;
  * every heading the spec below names must be found, in order, and nothing
    else may sit in the heading band;
  * every row must name a report type the vendored list defines (Table 9-19:
    a ColType spelled `[A-Za-z0-9]+`), and every non-empty cell must fall in
    exactly one column;
  * every table's row count must equal the spec's, and Tables 9-15 to 9-18
    must list the same report types in the same order;
  * the notes the interpretation relies on are matched by regular
    expression and their parsed values recorded.
A parse that fails any of these raises and writes nothing.

Usage
-----
    py -3.12 tools\\gen_report_validity.py [PDF] [--out PATH]

The PDF path is optional: it defaults to the SDK's install path, so no
Windows path has to be typed on a command line. It reads only the PDF and
writes only the generated file. It connects to nothing.
"""

import argparse
import collections
import hashlib
import os
import re
import sys

# A development tool, run from a source checkout: the package is imported
# from `src/` (no install needed), the sibling tools from this folder, and the
# generated files live in the package's `src/ledgerferry/data/`.
TOOLS_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_DIR = os.path.dirname(TOOLS_DIR)
for _path in (TOOLS_DIR, os.path.join(REPO_DIR, "src")):
    if _path not in sys.path:
        sys.path.insert(0, _path)
from ledgerferry import extract  # noqa: E402
from ledgerferry import reports  # noqa: E402

SCHEMA_DIR = os.path.join(REPO_DIR, "src", "ledgerferry", "data")
DEFAULT_PDF = os.path.join("C:" + os.sep, "Program Files", "Intuit", "IDN",
                           "QBSDK18.0", "doc", "pdf", "QBSDK_ProGuide.pdf")
DEFAULT_OUT = os.path.join(SCHEMA_DIR, reports.DOCUMENTED_VALIDITY_NAME)
FIRST_PAGE, LAST_PAGE = 115, 124

# Two glyphs further apart than this (points) are two cells. Measured on these
# pages: the widest gap inside one cell is a word space (~2.5 pt, `Supports
# all`, `Dates and Class`), the narrowest gap between two cells ~9 pt.
CELL_GAP = 4.0
# A cell's x may sit this far left of its column heading (X marks are
# centred, text cells are left-aligned to the heading).
COLUMN_SLACK = 2.0
# A heading is at most three lines, 10 pt apart; the table's caption sits
# 25 pt or more above the heading's last line.
HEADING_BAND = 21.0
# A cell continued onto a second line sits ~11 pt below its row; the next
# row is 15 pt below, and a note under a table at least 13 pt.
CONTINUATION = 12.0

# The tables, in the order the pages print them. `columns` are the headings
# after joining a multi-line heading (a line ending in `-` joins with no
# space, any other with one) and then dropping spaces and a trailing `*`, i.e.
# the token the generated row carries. `rows` is the row count the table must
# have -- the integrity check of the parse itself.
TableSpec = collections.namedtuple("TableSpec",
                                   "table pages caption columns rows")
TABLES = (
    TableSpec("9-11", (115,), "Table 9-11 Aging Reports: Valid Options",
              ("IncludeColumns", "ReportAgingAsOf", "IncludeAccounts"), 5),
    TableSpec("9-12", (115,), "Table 9-12 Job Reports: Valid Options",
              ("SummarizeColumnsBy", "Subcolumns", "EntityFilter"), 6),
    TableSpec("9-13", (116,), "Table 9-13 Time Reports: Valid Options",
              ("SummarizeColumnsBy", "ReportCalendar", "ReturnRows",
               "ReturnColumns"), 4),
    TableSpec("9-14", (117,), "Table 9-14 General Detail Reports: Valid Options",
              ("DatesAllowed", "AccountFilter", "IncludeAccounts",
               "ReportBalanceAsOf"), 34),
    TableSpec("9-15", (118,), "Table 9-15 General Summary Reports:",
              ("Dates", "CustomerJob", "Vendor", "Employee",
               "PayrollItemDetail"), 25),
    TableSpec("9-16", (119,), "Table 9-16 General Summary Reports:",
              ("Payee", "Rep", "Class", "ItemType", "ItemDetail"), 25),
    TableSpec("9-17", (120,), "Table 9-17 General Summary Reports:",
              ("ShipMethod", "Terms", "PaymentMethod", "SalesTaxCode",
               "Account"), 25),
    TableSpec("9-18", (121,), "Table 9-18 General Summary Reports:",
              ("Subcolumns", "ReturnRows", "ReturnColumns", "ReportCalendar",
               "ReportBasis"), 25),
    TableSpec("9-19", (122, 123, 124),
              "Table 9-19 Column types and corresponding data types",
              ("IncludeColumn", "DataType"), 101),
)
# The heading of the first column of each table (the row names).
_ROW_HEADING = {"9-19": "ColType"}
_DEFAULT_ROW_HEADING = "Report"

# The notes the interpretation in `reports.documented_rules` depends on, each
# matched on the page's own `extract_text()` (whitespace collapsed) and its
# captured value recorded in the generated file. A note that is not found
# fails the generation: the rules would otherwise rest on prose nobody read.
Note = collections.namedtuple("Note", "table page name pattern")
# The label of a note that sits on a page with no table (page 106's budget
# section); `reports._DOC_NOTE_RE` accepts it beside the table numbers.
BUDGET_SECTION = reports.DOCUMENTED_BUDGET_SECTION
NOTES = (
    # The dates the job tables' and the summary tables' `Dates` cover.
    Note("9-12", 115, "dates",
         r"NOTE ?Dates includes ((?:\w+, )+\w+)\. Reports support either "
         r"all dates or no dates\."),
    Note("9-15", 118, "dates",
         r"NOTE ?Dates includes ((?:\w+, )+\w+)\. Reports support either "
         r"all dates or no dates\."),
    # Every summary type supports TotalOnly whatever its row says.
    Note("9-15", 118, "every_type_supports",
         r"NOTE ?All report types support the value .Total Only. for "
         r"SummarizeColumnsBy\."),
    # The one report type that takes no dates at all.
    Note("9-15", 118, "no_dates",
         r"\*All reports except (\w+) also support macro/custom Dates"),
    # Table 9-14's two value columns are defaults, and None = not used.
    Note("9-14", 117, "defaults_none_unused",
         r"NOTE ?Values shown for IncludeAccount and ReportBalanceAsOf are "
         r"the default values used by QuickBooks if not specified in the "
         r"request\. .None. means the report doesn.t use the setting\."),
    # Table 9-11: IncludeAccounts only in the Collections Report.
    Note("9-11", 115, "include_accounts_only",
         r"IncludeAccounts is also an enum \(InUse or All\); ?as in "
         r"QuickBooks, this option is supported only in the (\w+) Report\."),
    # The meaning of an X, which is what makes an empty cell "not valid".
    Note("9-11", 115, "x_means_valid",
         r"An .X. in the column indicates that this is a valid request "
         r"option\."),
    # Page 106, "Budget Criterion", outside the tables. QuickBooks refuses
    # BalanceSheetBudgetOverview with AccountsAndClasses and
    # AccountsAndCustomers (3153, "parameters conflict"), and this paragraph is
    # why: a Balance Sheet budget takes `Accounts` only. It is read as two
    # notes -- the one value, and the two types the rule names -- and becomes
    # `DocumentedRules.conflicts`, which CLASSIFIES such a refusal and removes
    # nothing from the plan.
    Note(BUDGET_SECTION, 106, "balance_sheet_criterion",
         r"If you select a Balance Sheet report, you must always specify "
         r".(\w+). for the BudgetCriterion\."),
    Note(BUDGET_SECTION, 106, "balance_sheet_types",
         r"This rule applies to both (\w+) and (\w+)\."),
)
# The pages the notes are read from that no table is on.
NOTE_PAGES = tuple(sorted({note.page for note in NOTES}
                          - set(range(FIRST_PAGE, LAST_PAGE + 1))))


class ParseError(Exception):
    """The PDF did not read the way this generator was proven against."""


def _mul(a, b):
    return [a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3],
            a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
            a[4] * b[0] + a[5] * b[2] + b[4],
            a[4] * b[1] + a[5] * b[3] + b[5]]


def _widths(font):
    font = font.get_object()
    if "/Widths" not in font or "/FirstChar" not in font:
        raise ParseError("a table font carries no /Widths")
    first = int(font["/FirstChar"])
    return {first + index: float(width)
            for index, width in enumerate(font["/Widths"])}


def page_cells(reader, page_number):
    """[(x, y, text), ...] of one page, split into cells at glyph gaps."""
    from pypdf.generic import ContentStream
    page = reader.pages[page_number - 1]
    fonts = page["/Resources"]["/Font"]
    stream = ContentStream(page.get_contents(), reader)
    matrix = line = [1, 0, 0, 1, 0, 0]
    leading = spacing = word = 0.0
    size, widths, out = 1.0, {}, []
    for operands, operator in stream.operations:
        if operator == b"BT":
            matrix = line = [1, 0, 0, 1, 0, 0]
        elif operator == b"Tm":
            matrix = line = [float(value) for value in operands]
        elif operator in (b"Td", b"TD"):
            if operator == b"TD":
                leading = -float(operands[1])
            matrix = line = _mul([1, 0, 0, 1, float(operands[0]),
                                  float(operands[1])], line)
        elif operator == b"TL":
            leading = float(operands[0])
        elif operator == b"Tc":
            spacing = float(operands[0])
        elif operator == b"Tw":
            word = float(operands[0])
        elif operator == b"Tf":
            size = float(operands[1])
            widths = _widths(fonts[operands[0]])
        elif operator == b"T*":
            matrix = line = _mul([1, 0, 0, 1, 0, -leading], line)
        elif operator in (b"Tj", b"TJ", b"'", b'"'):
            if operator in (b"'", b'"'):
                matrix = line = _mul([1, 0, 0, 1, 0, -leading], line)
            items = (list(operands[-1]) if operator == b"TJ"
                     else [operands[-1]])
            cell, last_end = None, None
            for item in items:
                if not isinstance(item, str):
                    matrix = _mul([1, 0, 0, 1, -float(item) / 1000.0 * size,
                                   0], matrix)
                    continue
                for char in item:
                    width = widths.get(ord(char), 0.0) / 1000.0 * size
                    start = matrix[4]
                    if cell is not None and start - last_end > CELL_GAP:
                        out.append(tuple(cell))
                        cell = None
                    if cell is None:
                        cell = [matrix[4], matrix[5], ""]
                    cell[2] += char
                    last_end = start + width * matrix[0]
                    matrix = _mul([1, 0, 0, 1, width + spacing
                                   + (word if char == " " else 0.0), 0],
                                  matrix)
            if cell is not None:
                out.append(tuple(cell))
    return [(round(x, 1), round(y, 1), text) for x, y, text in out
            if text.strip()]


def _join(lines):
    """One multi-line heading or cell, top line first."""
    text = ""
    for part in lines:
        part = part.strip()
        if text.endswith("-"):
            text = text[:-1] + part
        elif text:
            text += " " + part
        else:
            text = part
    return text


def _token(heading):
    return heading.replace(" ", "").rstrip("*")


def _row_name(text, table):
    if table == "9-19":
        # `TxnID (see Note below)`: the parenthetical points at the page's
        # note, the ColType is the word.
        return re.sub(r"\s*\(see Note below\)\Z", "", text)
    # `AR AgingDetail` on page 115 is the type `ARAgingDetail` with a stray
    # space; a report type name never contains one.
    return text.replace(" ", "")


def _value(text):
    text = " ".join(text.split())
    return text.replace(" ", "_") if text else reports.NO_CHILD


def parse_table(spec, pages, defined):
    """[(page, row name, {column: cell text}), ...] for one table."""
    heading = _ROW_HEADING.get(spec.table, _DEFAULT_ROW_HEADING)
    rows, columns_x = [], None
    for page_number in spec.pages:
        cells = pages[page_number]
        anchors = sorted((cell for cell in cells if cell[2].strip() == heading),
                         key=lambda cell: -cell[1])
        # Page 115 carries two tables, each with its own `Report` heading,
        # and Table 9-19 repeats its heading at a page's foot; which anchor
        # is this table's is decided by its columns below.
        anchor = None
        for candidate in anchors:
            found = _headings(cells, candidate)
            if [token for token, _x in found] == list(spec.columns):
                anchor, columns_x = candidate, found
                break
        if anchor is None and columns_x is None:
            raise ParseError("Table %s: no heading row %s on page %d"
                             % (spec.table, ", ".join(spec.columns),
                                page_number))
        if anchor is None:
            # A continuation page with no heading of its own (page 123): the
            # page's left margin differs, so the columns are shifted by the
            # first column's offset, measured from the rows themselves.
            first_x = min(cell[0] for cell in cells
                          if re.match(r"\A[A-Za-z0-9]+\Z", cell[2].strip()))
            shift = first_x - columns_x_first
            local = [(token, x + shift) for token, x in columns_x]
            row_x, top = first_x, max(cell[1] for cell in cells) + 1
        else:
            columns_x_first = anchor[0]
            local, row_x, top = columns_x, anchor[0], anchor[1]
        rows += _rows(spec, cells, local, row_x, top, page_number, defined)
    if len(rows) != spec.rows:
        raise ParseError("Table %s parsed %d rows, the spec says %d"
                         % (spec.table, len(rows), spec.rows))
    return rows


def _headings(cells, anchor):
    """[(token, x), ...] of the headings on the anchor's band, left to right."""
    band = [cell for cell in cells
            if anchor[1] - 0.5 <= cell[1] <= anchor[1] + HEADING_BAND
            and cell[0] > anchor[0] + 1]
    stacks = []
    for cell in sorted(band, key=lambda cell: (cell[0], -cell[1])):
        if stacks and abs(stacks[-1][0] - cell[0]) <= 1.0:
            stacks[-1][1].append(cell[2])
        else:
            stacks.append([cell[0], [cell[2]]])
    return [(_token(_join(lines)), x) for x, lines in stacks]


def _rows(spec, cells, columns, row_x, top, page_number, defined):
    """The data rows below one heading, cells assigned to columns."""
    names = sorted((cell for cell in cells
                    if abs(cell[0] - row_x) <= COLUMN_SLACK and cell[1] < top
                    and cell[2].strip() != _ROW_HEADING.get(
                        spec.table, _DEFAULT_ROW_HEADING)),
                   key=lambda cell: -cell[1])
    rows, pending = [], None
    for x, y, text in names:
        if pending is not None:
            text, y = _join([pending[2], text]), pending[1]
            pending = None
        name = _row_name(text.strip(), spec.table)
        if name.endswith("-"):
            pending = (x, y, text)
            continue
        if spec.table == "9-19":
            ok = re.match(r"\A[A-Za-z0-9]{1,40}\Z", name)
        else:
            ok = name in defined
        if not ok:
            # The first left-column text that is not a row ends the table
            # (a note, or the next table's caption).
            break
        rows.append([y, name])
    if pending is not None:
        raise ParseError("Table %s: a row name ends in '-' and never "
                         "continues" % spec.table)
    bottom = rows[-1][0] - CONTINUATION if rows else top
    first_column = min(x for _token, x in columns)
    out = []
    for index, (y, name) in enumerate(rows):
        below = rows[index + 1][0] if index + 1 < len(rows) else bottom
        found = collections.defaultdict(list)
        for cx, cy, text in cells:
            if abs(cx - row_x) <= COLUMN_SLACK or not (below < cy <= y + 0.5):
                continue
            if cx < first_column - COLUMN_SLACK:
                # Left of every column and not a row name: a note's text,
                # never a cell.
                continue
            column = None
            for token, x in columns:
                if cx >= x - COLUMN_SLACK:
                    column = token
            if column is None:
                raise ParseError("Table %s row %s: a cell at x=%s is left of "
                                 "every column" % (spec.table, name, cx))
            found[column].append((-cy, text))
        values = {}
        for token, _x in columns:
            lines = [text for _cy, text in sorted(found.get(token, ()))]
            values[token] = _value(_join(lines))
        out.append((page_number, name, values))
    return out


def parse_notes(page_text):
    """{(table, name): captured text} for every note `NOTES` names."""
    out = {}
    for note in NOTES:
        text = " ".join(page_text[note.page].split())
        match = re.search(note.pattern, text)
        if not match:
            raise ParseError("Table %s: the note %s is not on page %d"
                             % (note.table, note.name, note.page))
        # Several groups are one value joined by '_' (page 106 names two
        # report types in one sentence).
        value = ("_".join(match.groups()) if match.groups()
                 else "present")
        out[(note.table, note.name)] = (note.page,
                                        "_".join(re.split(r",\s*", value)))
    return out


def measure(pdf_path):
    """(header facts, cell rows, note rows) for one ProGuide PDF."""
    import pypdf
    with open(pdf_path, "rb") as handle:
        data = handle.read()
    reader = pypdf.PdfReader(pdf_path)
    numbers = range(FIRST_PAGE, LAST_PAGE + 1)
    pages = {number: page_cells(reader, number) for number in numbers}
    page_text = {number: reader.pages[number - 1].extract_text()
                 for number in tuple(numbers) + NOTE_PAGES}
    defined = set(reports.report_types())
    cells, counts = [], collections.OrderedDict()
    order = {}
    for spec in TABLES:
        caption = " ".join(spec.caption.split())
        if not any(caption in " ".join(page_text[number].split())
                   for number in spec.pages):
            raise ParseError("Table %s: caption %r is not on page %s"
                             % (spec.table, spec.caption, spec.pages))
        rows = parse_table(spec, pages, defined)
        order[spec.table] = [name for _page, name, _values in rows]
        counts[spec.table] = (spec.pages, len(rows), len(spec.columns))
        for page_number, name, values in rows:
            for column in spec.columns:
                cells.append((spec.table, page_number, name, column,
                              values[column]))
    summary = [order[table] for table in ("9-15", "9-16", "9-17", "9-18")]
    if any(names != summary[0] for names in summary):
        raise ParseError("Tables 9-15 to 9-18 do not list the same report "
                         "types in the same order")
    notes = parse_notes(page_text)
    header = collections.OrderedDict((
        ("source-pdf", os.path.abspath(pdf_path)),
        ("source-bytes", str(len(data))),
        ("source-sha256", hashlib.sha256(data).hexdigest()),
        ("pages", "%d-%d" % (FIRST_PAGE, LAST_PAGE)),
        ("note-pages", ",".join(str(number) for number in NOTE_PAGES)),
    ))
    for table, (table_pages, rows, columns) in counts.items():
        header["table-" + table] = "pages %s rows %d columns %d" % (
            ",".join(str(number) for number in table_pages), rows, columns)
    header["cells"] = str(len(cells))
    header["notes"] = str(len(notes))
    return header, cells, notes


PROSE = (
    "LedgerFerry: what Intuit DOCUMENTS about request options per report type.",
    "",
    "GENERATED by gen_report_validity.py from the QBSDK 18.0 ProGuide,",
    "chapter 9, \"Valid Request Options for Individual Report Types\",",
    "Tables 9-11 to 9-19. Never hand-edit: the header counts are the",
    "integrity check (reports.documented_validity() refuses a file that",
    "disagrees with them).",
    "",
    "Product knowledge, identical for every company file at this SDK version,",
    "so it ships with the tool. This file is a TRANSCRIPTION -- one row per",
    "table cell -- and what a cell MEANS is decided in reports.py",
    "(documented_rules), next to the page that says so.",
    "",
    "Precedence: a MEASURED acceptance",
    "(src/ledgerferry/data/report-child-validity.txt) beats a documented",
    "'no'. Documentation can be stale; QuickBooks' own answer on this",
    "version cannot.",
    "",
    "Rows:",
    "  cell <table> <page> <ReportType|ColType> <Column> <Value>",
    "       Value is the cell's text, spaces as '_', '-' for an empty cell",
    "  note <table> <page> <name> <captured text, ', ' as '_'>",
    "       <table> is 'budget' for page 106's Budget Criterion paragraph,",
    "       which no table carries",
)


def render(header, cells, notes):
    out = ["# " + line if line else "#" for line in PROSE]
    out += ["# %s: %s" % (name, value) for name, value in header.items()]
    for table, page, name, column, value in cells:
        out.append("cell %s %d %s %s %s" % (table, page, name, column, value))
    for (table, name), (page, value) in sorted(notes.items()):
        out.append("note %s %d %s %s" % (table, page, name, value))
    return "\n".join(out) + "\n"


def write_checked(text, out_path):
    """Write `text` only once the loader has accepted it.

    The generated file is written beside its destination first, loaded back
    through `reports.documented_validity()` and interpreted through
    `reports.documented_rules()`, and only then moved into place -- so a
    file the tool would refuse is never published.
    """
    temp = out_path + ".tmp"
    with open(temp, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(text)
    try:
        loaded = reports.documented_validity(temp)
        reports.documented_rules(loaded)
    except Exception:
        os.remove(temp)
        raise
    os.replace(temp, out_path)


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="generate src/ledgerferry/data/%s from Intuit's ProGuide"
                    % reports.DOCUMENTED_VALIDITY_NAME)
    parser.add_argument("pdf", nargs="?", default=DEFAULT_PDF,
                        help="QBSDK_ProGuide.pdf (default %(default)s)")
    parser.add_argument("--out", default=DEFAULT_OUT,
                        help="where to write the table (default %(default)s)")
    args = parser.parse_args(argv)
    for value in (args.pdf, args.out):
        # The same spelling refusal as extract.py's path flags: a UNC
        # or device path would make Windows resolve and authenticate to that
        # host, and it is refused on its spelling alone.
        if not extract.is_local_path(value):
            raise SystemExit("error: not a plain local path: %s" % value[:60])
    header, cells, notes = measure(args.pdf)
    write_checked(render(header, cells, notes), args.out)
    print("wrote %s: %s cells from %d tables, %s notes (pages %s, sha256 %s)"
          % (args.out, header["cells"], len(TABLES), header["notes"],
             header["pages"], header["source-sha256"][:12]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
