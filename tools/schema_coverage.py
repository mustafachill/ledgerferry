#!/usr/bin/env python3
"""Query coverage: every request qbXML defines is accounted for, explicitly.

Why this module exists. A hand-written list of requests leaves everything
outside it invisible: qbXML 13.0 alone defines 102 `*QueryRq` requests, and a
hand-written list easily misses some -- `Lead`, the sales-tax family,
`AccountTaxLineInfo` and `BudgetSummaryReport` (the only way to reach budgets
at all) among them. This module is what stops such a gap from opening.

The list is derived from the schema, and the schema version matters: a list
derived from a 13.0 copy is a floor rather than the contract while the host
negotiates 18.0. The official SDK's `qbxmlops180.xsd` defines 110 requests;
the eight it adds over 13.0 are seven payroll requests (`Paycheck` among
them) and `Alert`. Re-pointing the list at another schema needs no change in
this module, which is what the version-in-the-header design is for.

The rule it enforces (`gaps()`, asserted by `test_extract.py`): every request
name in the vendored schema list is either

  * derived from `qbxml.QUERY_REGISTRY`, i.e. the tool may send it, or
  * named in `NOT_SENT` below -- which is EMPTY and kept empty by a test:
    nothing is left unsent by our judgment,

and nothing is in both, and the allow-list contains no name the schema does
not define. A request that is in neither table fails the test -- it cannot be
silently absent.

Being in the registry is not the same fact as being sent, so there is a fifth
check: every registry entry must be reachable from what the two tools really
emit (`sent_requests()`), or be named in `REGISTRY_ONLY` with its reason.
Without it the gate would count allow-list entries and call them "sent", and
a report request could sit in the registry with nothing sending it and no
reason written down.

The schema side is vendored data (`src/ledgerferry/data/qbxml-queryrq.txt`,
written by `gen_schema_names.py`), so no test touches the network. The
vendored file records which qbXML version it was derived from, and
`schema_version()` reads it back: a 13.0-derived list and an 18.0-derived
list are both valid inputs and nothing here changes between them. While the
recorded version is below the version the host negotiates, the list is a
floor: a request introduced after it cannot be known to be missing. It
records 18.0, which is what the host negotiates, so it is the contract.

What this module does NOT check is whether a request is well formed — that
is `SchemaValidationTests` in `test_extract.py`, which runs every request
either tool can build through a real XSD validator against the same SDK
schema. The two together are the claim: every request the schema defines is
accounted for, and every request we send is valid.

Reads one file in this repository. No QuickBooks, no COM, no network.
"""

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
from ledgerferry import qbxml  # noqa: E402
from ledgerferry import reports  # noqa: E402
from ledgerferry import spike  # noqa: E402

SCHEMA_DIR = os.path.join(REPO_DIR, "src", "ledgerferry", "data")
VENDORED_PATH = os.path.join(SCHEMA_DIR, "qbxml-queryrq.txt")

_VERSION_HEADER_RE = re.compile(r"^#\s*qbxml-version:\s*(\d{1,2}\.\d)\s*\Z")
_COUNT_HEADER_RE = re.compile(r"^#\s*requests:\s*(\d+)\s*\Z")
_REQUEST_RE = re.compile(r"^\w+QueryRq\Z")


# ---------------------------------------------------------------------------
# The requests this tool does not send: NONE
# ---------------------------------------------------------------------------
#
# EMPTY, and `test_extract.CoverageTests.
# test_nothing_is_left_unsent_by_decision` keeps it empty. The rule it
# enforces: nothing is left out by our judgment. The only thing that may keep
# data out of an extraction is QuickBooks refusing a request with a status
# code -- and that request is still sent and its code recorded
# (extract.KNOWN_GAPS, the error entries, the report sidecar).
#
# Requests that look unsendable are all sent, and what each needed was a
# parameter, not a reason:
#
#   EntityQueryRq, TermsQueryRq, ReceivePaymentToDepositQueryRq
#       the bare tag (qbxml.LIST_TYPES / extract._env_targets);
#   BillToPayQueryRq, ItemAssembliesCanBuildQueryRq, SalesTaxReturnLineQueryRq
#       their required references, taken from the Vendor,
#       ItemInventoryAssembly and ItemSalesTax records the same run already
#       extracted (extract.PARAMETER_SOURCES);
#   DataEventRecoveryInfoQueryRq and the three *SubscriptionQueryRq
#       SubscriberID 0, the subscription three through ProcessSubscription
#       (qbxml.SUBSCRIPTION_TYPES).
#
# `gaps()` still reads this table, so the machinery that makes a deliberate
# omission visible stays: a name added here is reported by `summary()` and
# fails the test that keeps the table empty -- leaving a request unsent is
# not a decision to take by adding a line.
NOT_SENT = {}
# The two report requests below are NOT listed here, because the reasons one
# might give for skipping them do not hold ("this duplicates data we already
# have" is never a reason to skip something):
#
#   TimeReportQueryRq            All four of its types are renderings of
#       TimeTracking rows that are extracted in full (REGISTRY_ONLY below,
#       derived).
#   CustomSummaryReportQueryRq   Group CustomSummaryReportQuery REQUIRES
#       SummarizeColumnsBy and SummarizeRowsBy, so the report is defined
#       inline by the request and no saved definition exists to be missing.
#       Its one type, CustomSummary, is a rendering.
#
# Both are in `qbxml.META_TYPES`, which is what makes them sendable at all;
# without that, `gaps()` would report them as unaccounted.


# Requests that are in the registry on purpose and that nothing sends. The
# registry is the read-only allow-list, so an entry here costs nothing at
# runtime -- but it must not be counted as covered, because "covered" is the
# whole claim this module makes.
#
# Being in the allow-list and being sent are two different facts: list and
# transaction entries are forced into extract.TARGETS (LIST_CAPABILITIES /
# TXN_CAPABILITIES raise at import for a name they do not know), but
# META_TYPES is matched by the hand-written _env_targets() and REPORTS, so a
# meta entry could sit in the registry forever with nothing sending it and
# no reason written down anywhere. That is how a report request could be
# registered and never sent.
#
# The table is DERIVED, never hand-written: it is every report request whose
# EVERY report type is a rendering (`reports.RENDERINGS`, each naming the
# source that carries its rows and the cross-check that proves that source
# complete) and that the legacy reports do not send either. On a default plan
# that is `CustomDetailReportQueryRq`, `CustomSummaryReportQueryRq` and
# `TimeReportQueryRq`; `JobReportQueryRq` carries only renderings too, but
# two job summaries still send it, so it is emitted and not here. This is not
# the duplication argument: a rendering is excused only by a source PROVEN
# complete at run time, and a failed proof fails the run. Moving one type of
# such a request back into the plan removes the request from this table with
# no edit here.


def _legacy_requests():
    """The report request tags the legacy reports send (extract.REPORTS
    and their per-year budget requests), from the plan builder itself."""
    return frozenset(report.request + "QueryRq"
                     for report in extract.report_plan("2000-01-01",
                                                       "2000-12-31"))


def rendered_only_requests(renderings=None, legacy=None):
    """{request tag: reason} of the report requests nothing sends: every
    type the request carries is a rendering, and the legacy reports do not
    send it. The reason names the types and the proofs they rest on."""
    renderings = reports.RENDERINGS if renderings is None else renderings
    legacy = _legacy_requests() if legacy is None else frozenset(legacy)
    carried = {}
    for name, request in reports.REQUEST_BY_TYPE.items():
        carried.setdefault(request, []).append(name)
    out = {}
    for request, names in sorted(carried.items()):
        if request in legacy or not all(name in renderings
                                        for name in names):
            continue
        proofs = sorted({proof for name in names
                         for proof in renderings[name].proofs})
        out[request] = ("carries only renderings (%s), whose rows a planned "
                        "source carries (reports.RENDERINGS; proven by %s)"
                        % (", ".join(sorted(names)), ", ".join(proofs)))
    return out


REGISTRY_ONLY = rendered_only_requests()

_REQUEST_TAG_RE = re.compile(r"<(\w+QueryRq)[\s/>]")


def sent_requests():
    """Every request tag the tool can actually put on the wire.

    Read out of the two tools' own dry-run output rather than from their
    internals, so this is literally the set of requests they emit --
    `extract.dry_run_requests` covers TARGETS and the report plan,
    `spike.dry_run_requests` covers COUNT_TARGETS plus the host, company and
    cross-type TransactionQuery steps. Neither connects to anything.
    """
    names = set()
    for requests in (extract.dry_run_requests(qbxml.DEFAULT_QBXML),
                     spike.dry_run_requests(qbxml.DEFAULT_QBXML)):
        for _label, xml in requests:
            names.update(_REQUEST_TAG_RE.findall(xml))
    return frozenset(names)


def schema_version(path=None):
    """The qbXML version the vendored list was derived from.

    Read out of the file's own header, so the gate can say which version it
    is checking and a newer vendored list needs no code change.
    """
    for line in _lines(path):
        match = _VERSION_HEADER_RE.match(line)
        if match:
            return match.group(1)
    raise AssertionError(
        "%s carries no '# qbxml-version:' header; regenerate it with "
        "gen_schema_names.py" % os.path.basename(path or VENDORED_PATH))


def _lines(path=None):
    with open(path or VENDORED_PATH, encoding="utf-8") as handle:
        return handle.read().splitlines()


def declared_count(path=None):
    """How many requests the vendored file's own header says it lists."""
    for line in _lines(path):
        match = _COUNT_HEADER_RE.match(line)
        if match:
            return int(match.group(1))
    raise AssertionError(
        "%s carries no '# requests:' header; regenerate it with "
        "gen_schema_names.py" % os.path.basename(path or VENDORED_PATH))


def schema_requests(path=None):
    """The request names in the vendored list, as a frozenset.

    Comments and blank lines are skipped; every other line must be a bare
    `*QueryRq` name, and the number of names must equal the `# requests:`
    count the generator wrote into the header. That equality is the file's
    integrity check, and it lives here rather than in a test literal for two
    reasons: line-shape validation alone cannot see a deleted name,
    so a hand-edited list would silently shrink the set the gate compares
    against and every gap set would come back empty; and a hard-coded 102 in
    a test would have to be edited when the list is regenerated from a newer
    schema, which contradicts the promise that re-pointing needs no code
    change. The header moves with the file, so both hold.
    """
    name = os.path.basename(path or VENDORED_PATH)
    names = set()
    for number, line in enumerate(_lines(path), 1):
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        if not _REQUEST_RE.match(line):
            raise AssertionError(
                "%s line %d is not a *QueryRq name" % (name, number))
        names.add(line)
    if not names:
        raise AssertionError(
            "%s lists no requests; regenerate it with gen_schema_names.py"
            % name)
    declared = declared_count(path)
    if len(names) != declared:
        raise AssertionError(
            "%s lists %d request names but its header declares %d; it was "
            "edited by hand -- regenerate it with gen_schema_names.py"
            % (name, len(names), declared))
    return frozenset(names)


def gaps(path=None, allowed=None, not_sent=None, sent=None,
         registry_only=None):
    """What the coverage gate checks, as five sets that must all be empty.

    `unaccounted`  a request the schema defines that is neither in the
                   registry nor in NOT_SENT -- the silent absence this
                   module exists to stop.
    `not_in_schema` a name in the allow-list the schema does not define
                   (CreditCardRefundQueryRq was one, and QuickBooks answered
                   0x80040400 for it).
    `both`         a request that is both in the registry and listed as not
                   sent.
    `stale`        a NOT_SENT entry the schema does not define, i.e. a reason
                   that no longer refers to anything.
    `unreachable`  a registry entry nothing sends and that is not in
                   REGISTRY_ONLY. Without this set the gate would measure the
                   allow-list and call it "sent", which is a different and
                   weaker claim.
    """
    schema = schema_requests(path)
    allowed = frozenset(qbxml.ALLOWED_REQUESTS if allowed is None else allowed)
    skipped = frozenset(NOT_SENT if not_sent is None else not_sent)
    emitted = frozenset(sent_requests() if sent is None else sent)
    only = frozenset(REGISTRY_ONLY if registry_only is None else registry_only)
    return {
        "unaccounted": schema - allowed - skipped,
        "not_in_schema": allowed - schema,
        "both": allowed & skipped,
        "stale": skipped - schema,
        "unreachable": allowed - emitted - only,
    }


def summary(path=None):
    """One line of counts, for a report or a console run.

    "sent" means sent: the count is of requests the two tools emit, not of
    allow-list entries.
    """
    schema = schema_requests(path)
    emitted = sent_requests()
    return ("qbXML %s: %d requests defined, %d sent, %d not sent by "
            "decision, %d in the registry only"
            % (schema_version(path), len(schema), len(schema & emitted),
               len(NOT_SENT), len(REGISTRY_ONLY)))


if __name__ == "__main__":
    print(summary())
    for name, missing in sorted(gaps().items()):
        print("%s: %d%s" % (name, len(missing),
                            (" " + ", ".join(sorted(missing))) if missing else ""))
