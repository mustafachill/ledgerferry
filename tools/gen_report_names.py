#!/usr/bin/env python3
"""Generate the vendored lists of qbXML report type values and report columns.

Report types must not be a hand-written list: a list that omits
`GeneralDetailReportType` values (34 of the schema's 93 report types) would
silently miss QuickBooks' own computed GL postings (the COGS and
Inventory-Asset lines it posts per sale are on no `InvoiceRet`). So the report
types are vendored data with a coverage gate over them (`reports.py`), and
this script is how that data is produced.

    py -3.12 tools\\gen_report_names.py [path to qbxmlops<ver>.xsd]

The path is optional on purpose: it defaults to the SDK's own install path, so
a bare invocation works. A Windows path typed on a command line is a hazard in
its own right (some shells rewrite backslashes), and the fewer paths have to
be typed, the fewer can be mangled.

Two files are written, both into `src/ledgerferry/data/`:

  * `qbxml-reporttypes.txt`   the ten report enumerations -- the 93 report
                              types, one per line with the enumeration it
                              came from;
  * `qbxml-reportcolumns.txt` `IncludeColumn`, `SummarizeRowsBy` and
                              `SummarizeColumnsBy`, which say which columns
                              and which row/column grains a request may ask
                              for. A hand-typed list of 75 column names is
                              the thing these gates exist to prevent.

This follows `gen_schema_names.py`'s conventions deliberately: the header
records the qbXML version, the **absolute** source path and
the sha256 of the schema's **bytes** (the 18.0 schema is CRLF, so a text-mode
hash would record a digest that is on no disk), and it records the **count**,
which is the file's integrity check against hand-editing -- line shape alone
cannot see a deleted name.

One difference from `gen_schema_names.py`: the
request elements it lists are declared in the *operations* schema
(`qbxmlops180.xsd`), but the ten report enumerations are **not** -- they are
declared in `qbxml180.xsd`, which the operations schema `<xsd:include>`s.
So this script reads the operations schema (for the version, and because that
is the one entry point the rest of this tool already points at) and then
the file it includes, and records the path and digest of **both**.

Reads local files and writes two files in this repository. It makes no network
call, opens no QuickBooks session and needs no pywin32.
"""

import datetime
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
import gen_schema_names  # noqa: E402

SCHEMA_DIR = os.path.join(REPO_DIR, "src", "ledgerferry", "data")
REPORT_TYPES_NAME = "qbxml-reporttypes.txt"
REPORT_COLUMNS_NAME = "qbxml-reportcolumns.txt"
REPORT_TYPES_PATH = os.path.join(SCHEMA_DIR, REPORT_TYPES_NAME)
REPORT_COLUMNS_PATH = os.path.join(SCHEMA_DIR, REPORT_COLUMNS_NAME)

# The SDK's default install path, so no path has to be typed. Built from
# os.sep rather than written with backslashes for the same reason the rest of
# this tool builds paths in Python.
DEFAULT_OPS_SCHEMA = os.path.join(
    "C:" + os.sep, "Program Files", "Intuit", "IDN", "Common", "tools",
    "validator", "qbxmlops180.xsd")

# The ten report enumerations. These are exactly the elements whose name
# ends in "ReportType" in the whole
# 18.0 schema set (the operations schema, qbxml180.xsd, qbxmltypes180.xsd and
# qbxmlso180.xsd declare no other), so the list is complete and not a
# selection.
REPORT_TYPE_ENUMERATIONS = (
    "GeneralSummaryReportType",
    "GeneralDetailReportType",
    "AgingReportType",
    "BudgetSummaryReportType",
    "JobReportType",
    "TimeReportType",
    "PayrollSummaryReportType",
    "PayrollDetailReportType",
    "CustomSummaryReportType",
    "CustomDetailReportType",
)

# What a report request may ask for per type. `IncludeColumn` is ONE global
# element shared by five of the ten report query groups (group
# GeneralDetailReportQuery, CustomDetailReportQuery, AgingReportQuery,
# PayrollDetailReportQuery and TimeReportQuery declare it; the other five
# declare none), so there is one list, not five.
REPORT_COLUMN_ENUMERATIONS = (
    "IncludeColumn",
    "SummarizeRowsBy",
    "SummarizeColumnsBy",
)

# One element declaration with an inline enumeration, e.g.
#   <xsd:element name="JobReportType">
#     <xsd:simpleType><xsd:restriction base="ENUMTYPE">
#       <xsd:enumeration value="ItemProfitability"/> ...
ELEMENT_RE = r'<xsd:element name="%s"\s*>'
ELEMENT_END = "</xsd:element>"
ENUMERATION_RE = re.compile(r'<xsd:enumeration value="([^"]*)"\s*/>')
ENUMERATION_TAG_RE = re.compile(r"<xsd:enumeration\b[^>]*>")
INCLUDE_RE = re.compile(r'<xsd:include schemaLocation="([^"]+)"\s*/>')
# A schemaLocation this script will resolve: a bare file name next to the
# operations schema, which is how Intuit ships it. Anything with a separator,
# a drive or a scheme is refused rather than resolved, because resolving it
# would let the input file decide which path (or which host) is opened.
PLAIN_NAME_RE = re.compile(r"\A[A-Za-z0-9._-]+\.xsd\Z")

HEADER = """\
# {title}, generated from Intuit's qbXML schema.
# Do not edit by hand: regenerate it (the command is below) instead.
#
# qbxml-version: {version}
# source-file: {source_file}
# source-sha256: {source_sha256}
# declared-in-file: {declared_file}
# declared-in-sha256: {declared_sha256}
# generated: {generated}
# values: {count}
{enumerations}#
# Regenerate, or re-point these lists at another schema, with one command.
# The path is optional: it defaults to the SDK's install path, and nothing is
# downloaded.
#
#   py -3.12 tools\\gen_report_names.py [path to qbxmlops<ver>.xsd]
#
# Provenance is the four source lines above. `source-file` is the absolute
# path of the operations schema this list was generated from and
# `declared-in-file` the absolute path of the schema it includes, which is
# where the enumerations are actually declared; each sha256 is the digest of
# that file's BYTES, so it equals `Get-FileHash` of the file it names even
# though the 18.0 schemas are CRLF. The authoritative copies ship with
# Intuit's QuickBooks Desktop SDK (installed under C:\\Program Files\\
# Intuit\\IDN\\Common\\tools\\validator). Use the UNPREFIXED qbxmlops<ver>.xsd:
# the SDK's QBA/QBC/QBO/QBU variants are other QuickBooks flavours and stop at
# 17.0, while the unprefixed file is the base/US schema. Neither schema is
# committed: they ship under Intuit's developer agreement, so only these
# generated lists are.
#
# The `values:` count is this file's integrity check. Line-shape validation
# alone cannot see a deleted line, so a hand-edited list would silently shrink
# the set the coverage gate compares against and every gap set would come back
# empty. `reports.py` reads the count, and the per-enumeration counts above,
# out of this header and refuses a file that disagrees with itself.
{extra}"""

EMPTY_VALUE_NOTE = """\
#
# One value is excluded, in the generator and not afterwards:
# `JobReportType` declares <xsd:enumeration value=""/> -- the empty string --
# which is a quirk of the schema file and not a report type; QuickBooks has
# nothing to answer for an empty type element. Excluding it here keeps the
# `values:` count the integrity check it is meant to be, which excluding it
# after generation would break. `excluded-empty` above records every
# enumeration an empty value was dropped from, so a second one cannot appear
# unnoticed.
"""


def read_bytes(path):
    """(bytes, text) of one schema file, or exit 2 with the reason.

    Bytes first, then decode: the digest must be of the file, not of
    newline-translated text (as in gen_schema_names). UnicodeDecodeError is
    caught here too, so a schema that is not UTF-8 exits 2 instead of ending
    in a traceback.
    """
    try:
        with open(path, "rb") as handle:
            raw = handle.read()
        return raw, raw.decode("utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        raise SystemExit("error: cannot read %s (%s)"
                         % (path, type(exc).__name__))


def included_schema(ops_path, ops_text):
    """The absolute path of the schema the operations schema includes.

    The ten report enumerations are declared in `qbxml<ver>.xsd`, not in the
    operations schema, so the file to read is the one named by the operations
    schema's own `<xsd:include>` -- never a path guessed from the version
    string. A schemaLocation that is not a bare file name is refused rather
    than resolved: the input file must not be able to decide which path, or
    which host, is opened.
    """
    directory = os.path.dirname(os.path.abspath(ops_path))
    for location in INCLUDE_RE.findall(ops_text):
        if not PLAIN_NAME_RE.match(location):
            raise SystemExit(
                "error: %s includes %r, which is not a plain file name next "
                "to it; refusing to resolve it"
                % (os.path.basename(ops_path), location))
        candidate = os.path.join(directory, location)
        if not os.path.exists(candidate):
            continue
        _raw, text = read_bytes(candidate)
        if all(re.search(ELEMENT_RE % name, text)
               for name in REPORT_TYPE_ENUMERATIONS):
            return candidate
    raise SystemExit(
        "error: none of the schemas %s includes declares the ten report "
        "enumerations; is it an operations schema (qbxmlops<ver>.xsd)?"
        % os.path.basename(ops_path))


def enumeration_values(text, name, source_name):
    """Every value of one inline enumeration, in the schema's own order.

    Every `<xsd:enumeration>` tag found must be parsed by the value pattern:
    a tag this cannot read would silently shorten the list, which is the one
    failure mode the counts in the header exist to catch.
    """
    match = re.search(ELEMENT_RE % name, text)
    if not match:
        raise SystemExit("error: %s declares no element %s"
                         % (source_name, name))
    end = text.find(ELEMENT_END, match.start())
    if end < 0:
        raise SystemExit("error: %s's %s declaration is not closed"
                         % (source_name, name))
    body = text[match.start():end]
    values = ENUMERATION_RE.findall(body)
    tags = ENUMERATION_TAG_RE.findall(body)
    if len(values) != len(tags):
        raise SystemExit(
            "error: %s's %s has %d enumeration tags but %d could be read; "
            "the generator's pattern does not cover this schema"
            % (source_name, name, len(tags), len(values)))
    if not values:
        raise SystemExit("error: %s's %s enumerates nothing"
                         % (source_name, name))
    return values


def collect(text, names, source_name):
    """{enumeration: (values,)} plus {enumeration: empty values dropped}.

    An empty value is not a report type and not a column: it is dropped here,
    in the generator, with the enumeration it came from recorded, so the
    counts in the header stay the integrity check.
    """
    kept, dropped = {}, {}
    for name in names:
        values = enumeration_values(text, name, source_name)
        kept[name] = tuple(value for value in values if value)
        if len(kept[name]) != len(values):
            dropped[name] = len(values) - len(kept[name])
    return kept, dropped


def render(title, kept, dropped, source, declared, version, extra=""):
    """The text of one vendored file.

    `source` and `declared` are each (absolute path, bytes): the operations
    schema and the schema it includes.
    """
    source_path, source_raw = source
    declared_path, declared_raw = declared
    lines = ["# enumeration: %s %d" % (name, len(values))
             for name, values in sorted(kept.items())]
    lines += ["# excluded-empty: %s %d" % (name, count)
              for name, count in sorted(dropped.items())]
    header = HEADER.format(
        title=title,
        version=version,
        source_file=os.path.abspath(source_path),
        source_sha256=hashlib.sha256(source_raw).hexdigest(),
        declared_file=os.path.abspath(declared_path),
        declared_sha256=hashlib.sha256(declared_raw).hexdigest(),
        generated=datetime.date.today().isoformat(),
        count=sum(len(values) for values in kept.values()),
        enumerations="".join(line + "\n" for line in lines),
        extra=extra,
    )
    body = sorted("%s %s" % (name, value)
                  for name, values in kept.items() for value in values)
    return header + "\n".join(body) + "\n"


def write(path, content):
    os.makedirs(SCHEMA_DIR, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(content)


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if len(argv) > 1:
        print(__doc__.strip().splitlines()[0], file=sys.stderr)
        print("usage: gen_report_names.py [path to qbxmlops<ver>.xsd]",
              file=sys.stderr)
        return 2
    ops_path = argv[0] if argv else DEFAULT_OPS_SCHEMA
    try:
        ops_raw, ops_text = read_bytes(ops_path)
        version = gen_schema_names.schema_version(ops_path, ops_text)
        if not gen_schema_names.VERSION_RE.match(version):
            raise SystemExit("error: %s is not a qbXML version" % version)
        declared_path = included_schema(ops_path, ops_text)
        declared_raw, declared_text = read_bytes(declared_path)
        source = (ops_path, ops_raw)
        declared = (declared_path, declared_raw)
        declared_name = os.path.basename(declared_path)
        types, types_dropped = collect(
            declared_text, REPORT_TYPE_ENUMERATIONS, declared_name)
        columns, columns_dropped = collect(
            declared_text, REPORT_COLUMN_ENUMERATIONS, declared_name)
    except SystemExit as exc:
        print(exc, file=sys.stderr)
        return 2
    write(REPORT_TYPES_PATH, render(
        "qbXML report type values", types, types_dropped, source, declared,
        version, extra=EMPTY_VALUE_NOTE if types_dropped else ""))
    write(REPORT_COLUMNS_PATH, render(
        "qbXML report column and grain values", columns, columns_dropped,
        source, declared, version))
    for path, kept, dropped in ((REPORT_TYPES_PATH, types, types_dropped),
                                (REPORT_COLUMNS_PATH, columns,
                                 columns_dropped)):
        print("wrote %s (%d values, qbXML %s)"
              % (path, sum(len(v) for v in kept.values()), version))
        for name in sorted(kept):
            print("    %-26s %3d%s"
                  % (name, len(kept[name]),
                     "  (%d empty value dropped)" % dropped[name]
                     if name in dropped else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main())
