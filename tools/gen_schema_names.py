#!/usr/bin/env python3
"""Generate the vendored list of qbXML `*QueryRq` request names.

The coverage gate (`schema_coverage.py`, asserted by `test_extract.py`) needs
to know every request qbXML defines, so that every one of them is in
`qbxml.QUERY_REGISTRY` and really sent (`NOT_SENT` is empty and kept so).
Nothing may be silently absent, and the gate must not need the
network, so the names are vendored as data and this script is how that data
is produced.

Point it at an Intuit operations schema and it rewrites the vendored file:

    py -3.12 tools\\gen_schema_names.py <path to qbxmlops<ver>.xsd>

That one command is also how the list is re-pointed at another schema. A list
derived from an older copy (13.0, say) is a floor rather than the contract
while the host negotiates 18.0: a request introduced after 13.0 could not be
known to be missing. So the list comes from Intuit's own `qbxmlops180.xsd`,
the contract the host speaks. The gate reads the version out of the file's
own header, so either input is valid and no code changes with it.

Use the **unprefixed** `qbxmlops<ver>.xsd`. The SDK also ships `QBA`, `QBC`,
`QBO` and `QBU` prefixed variants (other QuickBooks flavours), and those stop
at 17.0; the unprefixed file is the base/US schema, which is what a US
company file needs.

Reads one local file and writes one file in this repository. It makes no
network call, opens no QuickBooks session and needs no pywin32.
"""

import datetime
import hashlib
import os
import re
import sys

# A development tool, run from a source checkout: the generated file lives in
# the package's `src/ledgerferry/data/`.
TOOLS_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_DIR = os.path.dirname(TOOLS_DIR)
SCHEMA_DIR = os.path.join(REPO_DIR, "src", "ledgerferry", "data")
VENDORED_NAME = "qbxml-queryrq.txt"
VENDORED_PATH = os.path.join(SCHEMA_DIR, VENDORED_NAME)

# The element declarations the gate is about. Intuit declares every request as
# a top-level element of the QBXMLMsgsRq choice, so this one pattern finds all
# of them and nothing else.
REQUEST_RE = re.compile(r'<xsd:element name="(\w+QueryRq)"')
# Intuit's own header comment: "qbXML version 13.0".
VERSION_COMMENT_RE = re.compile(r"qbXML version (\d{1,2}\.\d)")
# qbxmlops130.xsd -> 13.0, qbxmlops180.xsd -> 18.0 (the fallback).
VERSION_FILENAME_RE = re.compile(r"qbxmlops(\d{1,2})(\d)\.xsd\Z", re.IGNORECASE)
VERSION_RE = re.compile(r"^\d{1,2}\.\d\Z")
HEADER_BYTES = 4000

HEADER = """\
# qbXML `*QueryRq` request names, generated from an Intuit operations schema.
# Do not edit by hand: regenerate it (the command is below) instead.
#
# qbxml-version: {version}
# source-file: {source_file}
# source-sha256: {sha256}
# generated: {generated}
# requests: {count}
#
# Regenerate, or re-point this list at another schema, with one command
# (nothing is downloaded; the path is a local file):
#
#   py -3.12 tools\\gen_schema_names.py <path to qbxmlops<ver>.xsd>
#
# Provenance is the three source lines above: `source-file` is the absolute
# path this list was generated from and `source-sha256` is the digest of that
# file's bytes, so it equals `Get-FileHash` of the file it names. The
# authoritative copy of any version ships with Intuit's QuickBooks Desktop
# SDK (installed under C:\\Program Files\\Intuit\\IDN\\Common\\tools\\
# validator). Use the UNPREFIXED qbxmlops<ver>.xsd: the SDK's QBA/QBC/QBO/QBU
# variants are other QuickBooks flavours and stop at 17.0, while the
# unprefixed file is the base/US schema. Neither schema is committed: they
# ship under Intuit's developer agreement, so only this generated name list
# is.
#
# Limit of this list, stated plainly: it covers exactly the requests the
# recorded qbxml-version defines. While that version is lower than the one
# the QuickBooks host negotiates, a `*QueryRq` introduced after it is not in
# this list and the coverage gate cannot know it exists -- the list is then a
# floor, not the contract.
# Regenerating it from the version the host speaks removes that limit and
# nothing else needs to change: `schema_coverage.py` reads the version out of
# this header.
"""


def schema_version(path, text):
    """The qbXML version this schema file declares.

    Intuit's own header comment is the source; the file name is the fallback,
    because the gate must be able to say which version it is checking and a
    guessed version would make the whole claim worthless.
    """
    match = VERSION_COMMENT_RE.search(text[:HEADER_BYTES])
    if match:
        return match.group(1)
    match = VERSION_FILENAME_RE.search(os.path.basename(path))
    if match:
        return "%s.%s" % (match.group(1), match.group(2))
    raise SystemExit(
        "error: %s declares no qbXML version in its header comment and its "
        "name is not qbxmlops<ver>.xsd, so the version cannot be recorded"
        % os.path.basename(path))


def render(path, raw, text=None):
    """(content, version, names) of the vendored file for one schema file.

    `raw` is the schema's bytes and is what `source-sha256` hashes, so the
    recorded digest equals `Get-FileHash` / `sha256sum` of the file it names.
    Hashing the decoded string instead would record a digest of
    newline-translated text (the SDK's schemas are CRLF), and the vendored
    list's only provenance would stop being verifiable exactly when it
    matters.
    """
    if text is None:
        text = raw.decode("utf-8")
    version = schema_version(path, text)
    if not VERSION_RE.match(version):
        raise SystemExit("error: %s is not a qbXML version" % version)
    names = sorted(set(REQUEST_RE.findall(text)))
    if not names:
        raise SystemExit(
            "error: %s declares no *QueryRq elements; is it an operations "
            "schema (qbxmlops<ver>.xsd)?" % os.path.basename(path))
    header = HEADER.format(
        version=version,
        # The absolute path, not the base name: the next person has to be
        # able to regenerate the list, and the schema is not in this
        # repository (it ships under Intuit's developer agreement), so where
        # it is on disk is part of the provenance.
        source_file=os.path.abspath(path),
        sha256=hashlib.sha256(raw).hexdigest(),
        generated=datetime.date.today().isoformat(),
        count=len(names),
    )
    return header + "\n".join(names) + "\n", version, names


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if len(argv) != 1:
        print(__doc__.strip().splitlines()[0], file=sys.stderr)
        print("usage: gen_schema_names.py <path to qbxmlops<ver>.xsd>",
              file=sys.stderr)
        return 2
    path = argv[0]
    # Bytes, then decode: the digest must be of the file, not of
    # newline-translated text. UnicodeDecodeError is caught here too —
    # without it a schema that is not UTF-8 ends in a traceback instead of
    # the intended exit 2.
    try:
        with open(path, "rb") as handle:
            raw = handle.read()
        text = raw.decode("utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        print("error: cannot read %s (%s)" % (path, type(exc).__name__),
              file=sys.stderr)
        return 2
    content, version, names = render(path, raw, text)
    os.makedirs(SCHEMA_DIR, exist_ok=True)
    with open(VENDORED_PATH, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(content)
    print("wrote %s (%d requests, qbXML %s)"
          % (VENDORED_PATH, len(names), version))
    return 0


if __name__ == "__main__":
    sys.exit(main())
