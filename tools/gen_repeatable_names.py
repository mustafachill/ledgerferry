#!/usr/bin/env python3
"""Generate the vendored list of repeatable complex qbXML elements.

The CSV export (`csv_export.py`) writes one file per repeated child kind
(`Invoice.InvoiceLineRet.csv`). Which element names are repeated children
must not depend on the data of one company file, so it comes from the schema:
every pair (parent, child) in Intuit's qbXML schema where the child has a
complex type and can occur more than once inside the parent (its own
`maxOccurs` above 1 or `unbounded`, or a `xsd:choice`/`xsd:sequence`/
`xsd:group` around it that can repeat), for parents reachable from a
response (`*Ret`) element. The parent is part of the key because a name such
as `AccountRef` repeats in one structure and is a single child in another.

    py -3.12 tools\\gen_repeatable_names.py [path to qbxml<ver>.xsd]

Without an argument the highest unprefixed `qbxml<ver>.xsd` in the SDK's
validator folder is used. Use the UNPREFIXED file (the base/US schema, the
one that declares the `*Ret` response elements), not `qbxmlops<ver>.xsd` and
not a QBA/QBC/QBO/QBU variant. Reads one local file, writes
`src/ledgerferry/data/qbxml-repeatable.txt`; no network, no QuickBooks, no
pywin32. The schema is not committed (Intuit's developer agreement); only
this generated list is.
"""

import datetime
import glob
import hashlib
import os
import re
import sys
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_PATH = os.path.join(os.path.dirname(HERE), "src", "ledgerferry", "data",
                        "qbxml-repeatable.txt")
SDK_DIR = r"C:\Program Files\Intuit\IDN\Common\tools\validator"
XSD = "{http://www.w3.org/2001/XMLSchema}"
VERSION_COMMENT_RE = re.compile(r"qbXML version (\d{1,2}\.\d)")
VERSION_FILENAME_RE = re.compile(r"qbxml(\d{1,2})(\d)\.xsd\Z", re.IGNORECASE)
HEADER_BYTES = 4000
NAME_RE = re.compile(r"\A[A-Za-z0-9_]+\Z")

HEADER = r"""# qbXML repeatable complex children (Parent.Child), generated from Intuit's
# qbXML schema. Do not edit by hand: regenerate it instead.
#
# qbxml-version: {version}
# source-file: {source_file}
# source-sha256: {sha256}
# generated: {generated}
# pairs: {count}
#
# One `Parent.Child` pair per line: the complex element Child can occur more
# than once inside the element Parent, where Parent is reachable from a
# response (`*Ret`) element. Child's own maxOccurs is above 1 or "unbounded",
# or a choice/sequence/group around it repeats. Request structures
# (Add/Mod/Query) are not looked at. The CSV export (csv_export.py) writes
# each listed pair that occurs in a record as its own child file, so the file
# set follows the schema and not one company's data; a name that repeats in
# one parent and is single in another (AccountRef) is split only where it
# repeats. Regenerate with:
#
#   py -3.12 tools\gen_repeatable_names.py <path to qbxml<ver>.xsd>
#
# Use the UNPREFIXED qbxml<ver>.xsd of the QuickBooks Desktop SDK
# (C:\Program Files\Intuit\IDN\Common\tools\validator).
"""


def _repeats(node):
    value = node.get("maxOccurs")
    if value is None:
        return False
    if value == "unbounded":
        return True
    try:
        return int(value) > 1
    except ValueError:
        return False


def repeatable_pairs(root):
    """Sorted `Parent.Child` pairs: a complex element `Child` that can repeat
    inside the element `Parent`, where `Parent` is reachable from a
    top-level `*Ret` (response) element.

    Request structures (Add/Mod/Query) are not looked at: a `*Ref` may repeat
    there (a filter lists several accounts) while the same name is a single
    child of the record the extractor reads. The parent is part of the key for
    the same reason: `AccountRef` repeats inside a CategoryAccountMapping but
    is one child of an ExpenseLineRet. A choice/sequence/group between the
    parent and the child belongs to the parent."""
    top = {child.get("name"): child for child in root
           if child.tag == XSD + "element"}
    groups = {child.get("name"): child for child in root
              if child.tag == XSD + "group"}
    found = set()
    seen = set()
    visited = set()

    def is_complex(node):
        return node.find(XSD + "complexType") is not None

    def descend(name, node):
        """Look inside an element; a top-level one only once."""
        if node is top.get(name):
            if name in visited:
                return
            visited.add(name)
        walk(node.find(XSD + "complexType"), False, name)

    def walk(container, repeating, parent):
        for child in container:
            tag = child.tag
            if tag == XSD + "element":
                again = repeating or _repeats(child)
                ref = child.get("ref")
                if ref is not None:
                    name, node = ref, top.get(ref)
                else:
                    name, node = child.get("name"), child
                if node is not None and is_complex(node):
                    if again:
                        found.add(parent + "." + name)
                    descend(name, node)
            elif tag == XSD + "group":
                ref = child.get("ref")
                again = repeating or _repeats(child)
                if ref in groups and (ref, again, parent) not in seen:
                    seen.add((ref, again, parent))
                    walk(groups[ref], again, parent)
            elif tag in (XSD + "sequence", XSD + "choice", XSD + "all"):
                walk(child, repeating or _repeats(child), parent)
            elif tag in (XSD + "complexType", XSD + "complexContent",
                         XSD + "extension", XSD + "restriction"):
                walk(child, repeating, parent)

    for name, node in top.items():
        if name.endswith("Ret") and is_complex(node):
            descend(name, node)
    return sorted(found)


def schema_version(path, text):
    match = VERSION_COMMENT_RE.search(text[:HEADER_BYTES])
    if match:
        return match.group(1)
    match = VERSION_FILENAME_RE.search(os.path.basename(path))
    if match:
        return "%s.%s" % (match.group(1), match.group(2))
    raise SystemExit("error: %s declares no qbXML version" % path)


def default_schema():
    best = None
    for path in glob.glob(os.path.join(SDK_DIR, "qbxml*.xsd")):
        match = VERSION_FILENAME_RE.search(os.path.basename(path))
        if match and not os.path.basename(path).lower().startswith(
                ("qbxmlops", "qbxmltypes")):
            key = (int(match.group(1)), int(match.group(2)))
            if best is None or key > best[0]:
                best = (key, path)
    if best is None:
        raise SystemExit("error: no qbxml<ver>.xsd under " + SDK_DIR)
    return best[1]


def render(path, raw):
    text = raw.decode("utf-8")
    names = repeatable_pairs(ET.fromstring(raw))
    if not names:
        raise SystemExit("error: %s declares no repeatable complex element"
                         % os.path.basename(path))
    bad = [name for name in names
           if not all(NAME_RE.match(part) for part in name.split("."))]
    if bad:
        raise SystemExit("error: unsafe element names: %s" % bad[:5])
    header = HEADER.format(
        version=schema_version(path, text),
        source_file=os.path.abspath(path),
        sha256=hashlib.sha256(raw).hexdigest(),
        generated=datetime.date.today().isoformat(),
        count=len(names))
    return header + "\n".join(names) + "\n", names


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if len(argv) > 1:
        print("usage: gen_repeatable_names.py [path to qbxml<ver>.xsd]",
              file=sys.stderr)
        return 2
    path = argv[0] if argv else default_schema()
    try:
        with open(path, "rb") as handle:
            raw = handle.read()
        content, names = render(path, raw)
    except (OSError, UnicodeDecodeError, ET.ParseError) as exc:
        print("error: cannot read %s (%s)" % (path, type(exc).__name__),
              file=sys.stderr)
        return 2
    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    with open(OUT_PATH, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(content)
    print("wrote %s (%d pairs, from %s)" % (OUT_PATH, len(names),
                                           os.path.basename(path)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
