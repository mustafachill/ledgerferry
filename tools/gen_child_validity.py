#!/usr/bin/env python3
"""Generate `src/ledgerferry/data/report-child-validity.txt` from a finished extract root.

Why this exists
---------------
The XSD gate answers one question -- is this request an instance of Intuit's
schema? -- and it is blind by construction to a second one: a child a report
**query group** declares is not necessarily a child QuickBooks accepts for
every report **type** inside that group. `GeneralDetailReportQuery` declares
`ReportPostingStatusFilter`, so a `Journal` request carrying it is valid XML
and valid against the schema; QuickBooks answers **3151** ("Cannot use the
element X in this request.") to every one of them while `GeneralLedger` --
the same request, the same children minus that one -- answers `done`.

So per-type child validity is not a schema fact and cannot be derived from
one. It is a **measurement**, and this generator is what turns a live run's
own evidence into a table the plan can consult. Nothing here predicts a
status code: every row carries the code QuickBooks really returned, and the
rows are derived from `report-slices.ndjson` -- the per-slice evidence the
report phase appends as each slice lands -- never written by hand.

How a row is derived
--------------------
The sidecar records a key, a status and a status code; it does not record the
children the request carried. Those are **recomputed**, by rebuilding the
plan with `report_requests.plan()` on the root's own grid (`report_plan.grid`)
and its own start date, which is pure arithmetic and reproduces the keys the
run sent. A slice's pair set is then
`{(child, value), ...}` over `ReportBasis` and every child of the planned
request except `FiscalYear` (period data: the budget request takes a fiscal
year instead of a date range, and it is required there) and `IncludeColumn`
(R5's probe measures column acceptance per column already, and a slice's
column set is a count rather than a membership).

For a refused slice of type T the culprit comes from QuickBooks' own words
where the run kept them, and otherwise is isolated by **difference**; the tier
records which, because an inference is weaker than an answer:

  `named_by_quickbooks`         the sidecar line carries `refused_elements`,
                                i.e. the element (3151) or the element and
                                value (3152) QuickBooks quoted, and one of
                                them is a pair this slice really sent. No
                                inference at all. A refusal whose element
                                name was not kept has none of these, which is
                                why the tiers below exist.
  `isolated_within_type`        T has an accepted shape of its own and the
                                refused shape differs from the union of T's
                                accepted pairs by exactly one pair. The
                                strongest evidence there is: the same report
                                type, one child apart.
  `isolated_by_sibling_type`    T has no accepted shape at all, and the
                                refused shape differs from the union of the
                                pairs accepted on the **same request** (by
                                any type) by exactly one pair. This is an
                                inference: it says the pair is the only thing
                                T sends that no accepted request on that
                                request element carries. It is the Journal's
                                tier.
  `unattributed`                neither comparison leaves exactly one pair.
                                Zero candidates means the refused shape is
                                indistinguishable from an accepted sibling's,
                                so the refusal belongs to the **type**, not to
                                a child, and no child can be removed to fix
                                it. The row then carries `-` for child and
                                value and means "(type, every shape planned)
                                is refused with this code".

An `accepted` row is the positive half and needs no inference: every pair of
an accepted shape is a pair QuickBooks accepted for that type.

What it is NOT
--------------
This table describes **one company file at one QuickBooks version**. A
different file -- inventory sites enabled, a payroll subscription, another
edition -- may accept more. It is a floor, not a law, which is why
`reports.py` only ever uses it to *stop* sending something measured as
refused and never to claim that an unmeasured child would be refused.

Usage
-----
    py -3.12 tools/gen_child_validity.py <extract root> --shapes <verify.json>
    py -3.12 tools/gen_child_validity.py <root> --shapes none --out <path>

`--shapes` is required: a live shape verification JSON (metadata only:
report type names, element names and status codes) whose named refusals are
added, or `none`. The header records which QuickBooks the table was measured
on and how much it was measured from, never a path.

`--shapes none` leaves it out; a regeneration of the same root without it
drops that file's named refusals (AuditTrail's `ReportBasis` is in no other
source), and `forgotten_refusals` refuses it -- which is the point.

It only ever READS the root (the sidecar and the manifest) and writes the one
generated file inside this repository. It connects to nothing.
"""

import argparse
import collections
import hashlib
import json
import os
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
from ledgerferry import report_requests  # noqa: E402
from ledgerferry import reports  # noqa: E402

SCHEMA_DIR = os.path.join(REPO_DIR, "src", "ledgerferry", "data")
DEFAULT_OUT = os.path.join(SCHEMA_DIR, reports.CHILD_VALIDITY_NAME)
# `--shapes` has no default: a live shape verification (see
# `shape_evidence`) is named explicitly, or `none`.
NO_SHAPES = "none"
SIDECAR_NAME = "report-slices.ndjson"
MANIFEST_NAME = "manifest.json"

# The children a pair set never carries, each with its reason. Both are
# period/column DATA rather than a per-type capability question, and a
# candidate set they polluted would mis-attribute a refusal.
EXCLUDED_FROM_PAIRS = {
    "FiscalYear": "period data, and the budget request's one required child: "
                  "it is in every budget slice and in no other request, so "
                  "it can neither distinguish two shapes nor be dropped",
    "IncludeColumn": "R5's probe already measures column acceptance per "
                     "column, per type, and a slice carries a column SET "
                     "whose size differs between types -- so as a pair it "
                     "would add 75 candidates to every difference",
}


def _pairs(planned):
    """The (child, value) pairs one planned report's request carries."""
    out = set()
    if planned.basis:
        out.add(("ReportBasis", str(planned.basis)))
    for child, value in planned.children:
        if child in EXCLUDED_FROM_PAIRS:
            continue
        out.add((child, str(value)))
    return out


AS_OF_SCHEME = "as_of_fy_end"


def discovery_order(lines):
    """[(report type, child), ...] in the order QuickBooks first named each.

    The evidence of WHEN the plan changed. A root is written by a chain of
    plans because it is RESUMED: between two invocations this table is
    regenerated and a child QuickBooks named leaves the plan, so the slices a
    later invocation writes are spelled by a narrower plan than the slices
    before. The in-run correction produces a chain inside one invocation
    too, but from a lesson the TABLE does not hold yet, so those generations
    are `learned_generations()`' (read from the root's own
    `report-learned.ndjson`), not prefixes of this order.

    The sidecar is append-only and in run order, so the chain is readable
    rather than guessable. A token a 3152 named is a VALUE, not a child; it
    simply matches no group in the table and is harmless here.
    """
    out = []
    for line in lines:
        if line.get("status") != "refused":
            continue
        for name in line.get("refused_elements") or ():
            group = (line.get("type"), name)
            if isinstance(name, str) and group not in out:
                out.append(group)
    return out


def _without(refused, groups):
    """`refused` with every (type, child) group in `groups` taken out."""
    groups = set(groups)
    return {name: {pair: code for pair, code in pairs.items()
                   if (name, pair[0]) not in groups}
            for name, pairs in refused.items()}


def plan_generations(lines, refused=None):
    """Every generation of the plan this root's sidecar holds keys from.

    A refused child leaves the plan in the generation AFTER the one that
    measured it, so the slices that MEASURED a refusal are spelled by a plan
    that did not have it yet. Two generations are not enough: a root can hold
    `Journal` keys from THREE -- `Journal_m200002_Accrual_Posting` (nothing
    filtered), `Journal_m200002_Accrual` (the posting filter measured, the
    basis still sent) and `Journal_m200002` (the basis measured too). With
    only the effective plan and the registry, the lines in which QuickBooks
    itself NAMED `ReportBasis` would resolve to no planned slice at all, and
    the measurement would be forgotten by the very filter it produced, which
    is the one thing the multi-generation rule exists to prevent.

    So the chain is not enumerated by guesswork but READ: `discovery_order`
    gives the groups in the order QuickBooks named them, and the generations
    are the prefixes of that order -- the exact sequence of plans the run
    went through, longest-filtered first. Linear in the groups this root
    named, and ordered least-filtered LAST because `measure()` lets the later
    generation win, the registry's reading being the one it prefers.
    """
    refused = (reports.REFUSED_CHILD_VALUES if refused is None else refused)
    order = discovery_order(lines)
    tables = [refused]
    for cut in range(len(order), -1, -1):
        tables.append(_without(refused, order[cut:]))
    tables.append({})
    # Each generation twice: with Intuit's documented layer (what this code
    # sends) and without it (what plans without that layer sent). The
    # documented one FIRST, so the plan without it -- the less filtered
    # reading -- wins a key both spell, the same "registry wins" rule as
    # above.
    # And each of those over EVERY registry a root may have been written by
    # (`registries()`): an earlier registry sent all 93 types with more views
    # each. The earlier registry FIRST, so today's wins a key both spell.
    out = []
    for entries in registries():
        for documented in (None, reports.NO_DOCUMENTED_RULES):
            out += [reports.effective_plan(entries=entries, refused=table,
                                           documented=documented)
                    for table in tables]
    return out


# What the legacy registry sent (the registry before the short report plan),
# as differences from today's: every general summary with the subcolumn
# variant, the three statements also with the Month column variant, the as-of
# inventory summaries also per FY and cumulative, SalesTaxLiability also
# cumulative, InventoryValuationDetail monthly and as of each FY end, and the
# payroll types once over the whole range. A root written by that registry
# spells its keys by it, so without it a regeneration would leave their keys
# unplanned and forget the refusals they measured.
_STATEMENTS = ("TrialBalance", "BalanceSheetStandard", "ProfitAndLossStandard")
_AS_OF_INVENTORY = ("InventoryStockStatusByItem", "InventoryValuationSummary")
_PAYROLL = ("PayrollSummaryReportType", "PayrollDetailReportType")
# The legacy registry also differs in two entries:
# InventoryValuationSummaryBySite was per FY and cumulative, and
# GeneralLedger was monthly at both bases.
_BEFORE_SHORT_PLAN = {
    "InventoryValuationSummaryBySite": dict(periods=("per_fy", "cumulative")),
    "GeneralLedger": dict(bases=("Accrual", "Cash"), periods=("monthly",)),
}


def before_short_plan():
    """The legacy registry (comment above)."""
    out = []
    for entry in reports.REGISTRY:
        if (entry.report_type in reports.RENDERINGS
                and reports.GENERAL_LEDGER
                in reports.RENDERINGS[entry.report_type].sources):
            # The renderings are asked at Accrual only in the legacy registry: it has
            # no Cash view of any of them.
            entry = entry._replace(bases=("Accrual",))
        if entry.enumeration == "GeneralSummaryReportType":
            extra = dict(entry.extra, IncludeSubcolumns=(None, "1"))
            periods = entry.periods
            if entry.report_type in _STATEMENTS:
                extra["SummarizeColumnsBy"] = (None, "Month")
            if entry.report_type in _AS_OF_INVENTORY:
                periods = ("per_fy", "cumulative", "as_of_fy_end")
            if entry.report_type == "SalesTaxLiability":
                periods = ("per_fy", "cumulative")
            entry = entry._replace(extra=extra, periods=periods)
        elif entry.report_type == "InventoryValuationDetail":
            entry = entry._replace(periods=("monthly", "as_of_fy_end"))
        elif entry.enumeration in _PAYROLL:
            entry = entry._replace(periods=("once",))
        entry = entry._replace(**_BEFORE_SHORT_PLAN.get(entry.report_type,
                                                        {}))
        out.append(entry)
    return tuple(out)


def registries():
    """Every registry a root may have been written by, oldest first."""
    return (before_short_plan(), reports.REGISTRY)


def learned_generations(root):
    """[(entries, varying), ...]: the plans a root's IN-RUN lessons made.

    The in-run self-correction takes a child out of a type's plan the moment
    QuickBooks names it (`extract.LearnedRefusals`, read back from the root's
    own `report-learned.ndjson`), so the slices a run writes after a lesson
    are spelled by a plan with a refusal the shipped table does not hold --
    `plan_generations` only ever takes refusals OUT of the table, so those
    keys would resolve to nothing.
    One generation per lesson prefix, in the order they were learned, and
    each keyed the way the run keyed it: by the varying set of the plan
    before any lesson (`LearnedRefusals.varying`). A root with no lessons
    adds nothing.
    """
    learned = extract.LearnedRefusals(extract.Store(root))
    if not learned.entries:
        return []
    varying = learned.varying()
    out = []
    for cut in range(1, len(learned.entries) + 1):
        prefix = extract.LearnedRefusals()
        prefix.learn(learned.entries[:cut])
        out.append((prefix.plan_entries(), varying))
        # The same lessons over every registry a root may have been written by,
        # each keyed by that registry's own varying set.
        for registry in registries():
            base = reports.effective_plan(entries=registry)
            out.append((
                reports.effective_plan(entries=registry,
                                       refused=prefix.overlay()),
                {entry.report_type: {child for child, values
                                     in entry.extra.items()
                                     if len(values) > 1}
                 for entry in base}))
    return out


def whole_range_generation():
    """The registry with every type on the group default `once` scheme.

    The plan's period schemes can change between versions, not only its
    children: crash-class detail reports moved from whole-range `once` to
    `per_fy`, so a root written before that holds `<Type>_all_Accrual`
    slices that resolve to no generation of the children chain, and their
    evidence would contribute nothing. One whole-range spelling of every
    type resolves them; a key it spells that some other generation also
    spells is overridden by that generation (this one is tried FIRST), so it
    can only add a reading, never change one.
    """
    return tuple(entry._replace(periods=("once",))
                 for entry in reports.effective_plan(
                     entries=before_short_plan(), refused={},
                     documented=reports.NO_DOCUMENTED_RULES)
                 # A budget request takes a FiscalYear, never a date range,
                 # so it has no whole-range spelling.
                 if "FiscalYear" not in entry.extra)


def plan_todays(lines, started, grid):
    """Every `today` the root's own as-of slices were planned with.

    `as_of_fy_end` is the one scheme whose slice set depends on the run date:
    it asks as of each fiscal-year end AND as of today. A root resumed on a
    later day therefore holds as-of-today keys for BOTH days, while the
    manifest's `started_at` names only the latest invocation -- so a single
    `today` leaves the earlier day's keys unresolvable.

    The dates are read off the slice lines' own `to` field, never parsed out
    of a label: the as-of window ends on the as-of date. Dates the grid
    already yields as fiscal-year ends are dropped, because planning with
    them produces the identical key set -- so this stays two or three plans
    rather than one per fiscal year.
    """
    from_grid = {end for _label, _start, end, _fy
                 in report_requests.scheme_slices(AS_OF_SCHEME, grid,
                                                  started)}
    extra = {str(line["to"]) for line in lines
             if line.get("scheme") == AS_OF_SCHEME and line.get("to")}
    return [started] + sorted(extra - from_grid)


_PROVISIONAL_FACT = reports._PROVISIONAL_FACT


def _provisional(phase):
    """The report types whose accepted column set this root only BOUNDED.

    Read off the root's own probe section (`report_plan.probe.bounded`),
    which is where R5 records "QuickBooks refused and named nothing this code
    could drop". Those types' accepted shapes are floors, and a floor read as
    the truth would make every later run permanently narrower.
    """
    probe = phase.get("probe")
    bounded = (probe or {}).get("bounded")
    if not isinstance(bounded, list):
        return ()
    return tuple(sorted(name for name in bounded if isinstance(name, str)
                        and name != reports.NO_CHILD))


def forgotten_refusals(root, rows, on_disk=None, header=None,
                       fingerprint=None, raw=None):
    """The measured refusals a regeneration of THIS root would lose.

    The depth-independent half of the generation problem. `plan_generations`
    enumerates the generations a root can hold keys from, and an enumeration
    can be short: a root a fourth plan wrote would leave keys unresolvable
    again, the rows derived from them would silently vanish, and
    `effective_plan()` would start re-sending a child QuickBooks was measured
    to refuse, with nothing to say so.

    So the invariant is checked instead of trusted, and it is checked on the
    only thing that carries behaviour: the (type, child, value) pairs
    `_validity_tables` turns into a filter, plus the types it records as
    refused in every shape. A pair that is gone is a measurement forgotten. A
    whole-shape row that is gone while the type gained a named pair is NOT a
    loss -- that is the `unattributed` class ending, which is the point of
    keeping QuickBooks' own element name.

    It only applies while the table on disk describes the SAME root: a table
    generated from another extraction says nothing about this one. The table
    names no path, so "the same root" is the same sidecar, and the sidecar is
    append-only: the table was generated from its first `source-lines` lines,
    `source-bytes` bytes, and a root that has grown since still starts with
    exactly those. So this root is the same root when it is at least as long
    as the header says AND its first `source-bytes` bytes end with a newline
    and hold exactly `source-lines` complete lines: a grown root of the same run passes, a
    shorter or differently shaped one does not. `fingerprint` is this root's
    (complete lines, bytes) and `raw` the bytes `read_sidecar` used (both
    read here when not given; an unreadable root is never the same). With a
    fingerprint and no bytes, only an equal length proves the prefix.
    """
    on_disk = reports.child_validity() if on_disk is None else on_disk
    header = reports.child_validity_header() if header is None else header
    if not on_disk:
        return []
    try:
        want_lines = int(header.get("source-lines"))
        want_bytes = int(header.get("source-bytes"))
    except (TypeError, ValueError):
        return []
    if fingerprint is None:
        try:
            lines, raw, _digest = read_sidecar(root)
        except (OSError, ValueError):
            return []
        fingerprint = (len(lines), len(raw))
    have_lines, have_bytes = (int(part) for part in fingerprint)
    if have_lines < want_lines or have_bytes < want_bytes:
        return []
    if raw is not None:
        # The table was cut at a line end: a prefix that ends mid-line is
        # another sidecar, whatever it holds before the cut.
        if raw[want_bytes - 1:want_bytes] != b"\n":
            return []
        prefix_lines = _complete_lines(raw[:want_bytes])
    else:
        prefix_lines = have_lines if have_bytes == want_bytes else None
    if prefix_lines != want_lines:
        return []
    pairs_now, shapes_now = set(), set()
    for verdict, _code, _tier, name, child, value in rows:
        if verdict != "refused":
            continue
        if child == reports.NO_CHILD:
            shapes_now.add(name)
        else:
            pairs_now.add((name, child, value))
    lost = []
    for row in on_disk:
        if row.verdict != "refused":
            continue
        if row.child == reports.NO_CHILD:
            if row.report_type not in shapes_now and not any(
                    name == row.report_type for name, _c, _v in pairs_now):
                lost.append("%s (every shape)" % row.report_type)
        elif (row.report_type, row.child, row.value) not in pairs_now:
            lost.append("%s.%s=%s" % (row.report_type, row.child, row.value))
    return sorted(set(lost))


def source_description(manifest):
    """The header's `source` fact: which QuickBooks the table was measured
    on, never where. QuickBooks Desktop's major version N is the year
    1990 + N (34 is 2024); a manifest without one says only "QuickBooks
    Desktop"."""
    host = manifest.get("host") if isinstance(manifest, dict) else None
    major = ((host or {}).get("major_version")
             if isinstance(host, dict) else None)
    try:
        year = 1990 + int(major)
    except (TypeError, ValueError):
        year = None
    product = ("QuickBooks Desktop %d" % year if year and year > 2000
               else "QuickBooks Desktop")
    return "measured on a %s company file" % product


def _complete_lines(raw):
    """How many sidecar lines `read_sidecar` would use from `raw` (complete,
    non-blank, JSON objects with a key)."""
    cut = raw.rfind(b"\n")
    used = raw[:cut + 1] if cut >= 0 else b""
    count = 0
    for text in used.decode("utf-8", errors="replace").splitlines():
        if not text.strip():
            continue
        try:
            loaded = json.loads(text)
        except ValueError:
            continue
        if isinstance(loaded, dict) and isinstance(loaded.get("key"), str):
            count += 1
    return count


def read_sidecar(root):
    """(lines, bytes read, sha256 of exactly those bytes).

    Only COMPLETE lines are used, and the digest covers exactly the bytes the
    rows were derived from: the sidecar is append-only and may still be
    growing while this runs, so a digest of "the whole file" would describe
    bytes that are not in the table.
    """
    with open(os.path.join(root, SIDECAR_NAME), "rb") as handle:
        raw = handle.read()
    cut = raw.rfind(b"\n")
    used = raw[:cut + 1] if cut >= 0 else b""
    lines = []
    for text in used.decode("utf-8").splitlines():
        if not text.strip():
            continue
        try:
            loaded = json.loads(text)
        except ValueError:
            continue
        if isinstance(loaded, dict) and isinstance(loaded.get("key"), str):
            lines.append(loaded)
    return lines, used, hashlib.sha256(used).hexdigest()


def _named_pair(line, pairs):
    """The (child, value) pair QuickBooks itself named, or None.

    `refused_elements` is the union of the element and value names a 3151 or
    3152 quoted, already gated twice on the way in (the `element` /
    `enumerated value` phrase and `reports.SCHEMA_VOCABULARY`). A slice sends
    exactly one value per child, so either name identifies the pair: a 3151
    names the element and the value is the one this shape carried, and a 3152
    names both and they agree. Anything that resolves to no pair, or to more
    than one, is left to the difference tiers.
    """
    named = [token for token in (line.get("refused_elements") or ())
             if isinstance(token, str)]
    if not named:
        return None
    by_child = dict(pairs)
    by_value = {value: child for child, value in pairs}
    hits = set()
    for token in named:
        if token in by_child:
            hits.add((token, by_child[token]))
        elif token in by_value:
            hits.add((by_value[token], token))
    return hits.pop() if len(hits) == 1 else None


SHAPES_ADDED_PREFIX = "+"


def shape_evidence(path):
    """(rows Counter, skipped count, sha256) from a live shape verification.

    The second measured source: a JSON file of per-type live answers, written
    by a verification that sent one CLEANED request per type and then the same
    request with ONE removed child added back alone. Its shape, per report
    type:

        {"present_in_plan": [child, ...],
         "cleaned": {"status": code, "named": [...]},
         "+<child>": {"status": code, "named": [...]}, ...}

    Only the `+<child>` entries are read, and only the unambiguous ones,
    because they are the only ones whose request is known exactly: the
    cleaned shape plus that one child at the one value the registry sends
    it with. A 3151 that NAMES that very child is a `named_by_quickbooks`
    refusal of (type, child, value); a status 0 is an acceptance of it.
    Everything else -- a refusal naming another element (PhysicalInventory-
    Worksheet's `ReportPeriod`), a name outside the vocabulary (`<other>`), a
    child the registry sends at more than one value -- is skipped and
    counted, never guessed. The cleaned shape itself is not read: which
    children it carried is the verification's own construction, not
    something this file records.
    """
    with open(path, "rb") as handle:
        raw = handle.read()
    data = json.loads(raw.decode("utf-8"))
    if not isinstance(data, dict):
        raise SystemExit("error: the shape evidence is not a JSON object")
    rows, skipped = collections.Counter(), 0
    # The values a `+<child>` answer stands for are the ones the legacy
    # registry sent when the verification ran, which still fanned the
    # subcolumn variant out on every general summary.
    sent_by = {entry.report_type: entry for entry in before_short_plan()}
    for name, answers in sorted(data.items()):
        entry = sent_by.get(name)
        if entry is None or not isinstance(answers, dict):
            raise SystemExit("error: the shape evidence names %s, which is "
                             "not a vendored report type" % str(name)[:40])
        for label, answer in sorted(answers.items()):
            if not label.startswith(SHAPES_ADDED_PREFIX):
                continue
            child = label[len(SHAPES_ADDED_PREFIX):]
            if child == "ReportBasis":
                values = tuple(entry.bases)
            else:
                values = tuple(value for value in entry.extra.get(child, ())
                               if value is not None)
            status = (answer or {}).get("status")
            named = (answer or {}).get("named") or []
            if len(values) != 1 or not isinstance(status, int):
                skipped += 1
                continue
            value = str(values[0])
            if status == 0:
                rows[("accepted", 0, "shape", name, child, value)] += 1
            elif status in reports.OUR_REQUEST_CODES and named == [child]:
                rows[("refused", status, "named_by_quickbooks", name, child,
                      value)] += 1
            else:
                skipped += 1
    return rows, skipped, hashlib.sha256(raw).hexdigest()


def measure(root, shapes=None):
    """The table's rows and header facts, from one extract root.

    `shapes`, when given, is a live shape verification (`shape_evidence`)
    whose rows are added to the root's own -- named, never inferred.
    """
    with open(os.path.join(root, MANIFEST_NAME), encoding="utf-8") as handle:
        manifest = json.load(handle)
    phase = manifest.get("report_plan")
    if not isinstance(phase, dict) or not isinstance(phase.get("grid"), dict):
        raise SystemExit("error: this root's manifest carries no report_plan "
                         "grid, so its slices' shapes cannot be recomputed")
    grid_info = phase["grid"]
    started = str(manifest.get("started_at") or "")[:10]
    if len(started) != 10:
        raise SystemExit("error: this root's manifest carries no started_at, "
                         "so the as-of-today slices cannot be reproduced")
    grid = report_requests.grid_for_years(
        int(grid_info["first_fy"]), int(grid_info["last_fy"]),
        grid_info.get("first_month"))
    lines, used, _digest = read_sidecar(root)
    # EVERY generation of the plan, the registry LAST so that it wins: a root
    # written while a child was still sent spells its keys with that child's
    # fan-out, and a root written after the child left the plan does not, so
    # a key two generations spell is read as the registry's (which is also
    # what keeps the measurement that produced a filter from being forgotten
    # by that filter). `plan_generations` argues why two generations are not
    # enough and what this root measured; `plan_todays` why one `today` is
    # not either.
    by_key = {}
    for today in plan_todays(lines, started, grid):
        # A lesson's generation FIRST, so it only adds readings: a key the
        # registry chain also spells is read as the registry's.
        for entries, varying in learned_generations(root):
            for item in report_requests.plan(grid,
                                             require_verification=False,
                                             today=today, entries=entries,
                                             deduplicate=False,
                                             varying=varying):
                by_key[item.key] = item
        for entries in [whole_range_generation()] + plan_generations(lines):
            # `deduplicate=False`: a slice the plan now drops as a
            # byte-identical duplicate of another was still SENT and STORED
            # by the run being measured, so its key has to resolve or its
            # evidence is lost. Its shape is its twin's by definition, so
            # including it cannot mis-attribute anything.
            for item in report_requests.plan(grid,
                                             require_verification=False,
                                             today=today, entries=entries,
                                             deduplicate=False):
                by_key[item.key] = item

    accepted_by_type = collections.defaultdict(collections.Counter)
    accepted_pairs_by_request = collections.defaultdict(set)
    refused_slices = []
    read = unplanned = verification = sub_slices = 0
    for line in lines:
        key = line["key"]
        if key.startswith(report_requests._FY_VERIFY_PREFIX + "_"):
            verification += 1
            continue
        if line.get("split_of"):
            # A sub-slice carries its parent's shape over a shorter period,
            # so it adds no pair the parent does not already contribute.
            sub_slices += 1
            continue
        item = by_key.get(key)
        if item is None:
            unplanned += 1
            continue
        read += 1
        pairs = _pairs(item)
        if line.get("status") == "done":
            accepted_by_type[item.report_type].update(pairs)
            accepted_pairs_by_request[item.request] |= pairs
        elif line.get("status") == "refused":
            refused_slices.append((item, line.get("statusCode"), pairs, line))

    rows = collections.Counter()
    for name, counted in accepted_by_type.items():
        for (child, value), count in counted.items():
            rows[("accepted", 0, "shape", name, child, value)] += count
    for item, code, pairs, line in refused_slices:
        named = _named_pair(line, pairs)
        if named is not None:
            rows[("refused", int(code or 0), "named_by_quickbooks",
                  item.report_type) + named] += 1
            continue
        own = set(accepted_by_type.get(item.report_type) or ())
        if own:
            candidates = pairs - own
            tier = "isolated_within_type"
        else:
            candidates = pairs - accepted_pairs_by_request.get(item.request,
                                                               set())
            tier = "isolated_by_sibling_type"
        if len(candidates) == 1:
            child, value = sorted(candidates)[0]
        else:
            tier, child, value = "unattributed", "-", "-"
        rows[("refused", int(code or 0), tier, item.report_type,
              child, value)] += 1
    shape_facts = []
    if shapes is not None:
        shape_rows, skipped, _shape_digest = shape_evidence(shapes)
        rows.update(shape_rows)
        # Counts only: the header names no path and no digest of the file.
        shape_facts = [("shapes-rows", str(len(shape_rows))),
                       ("shapes-skipped", str(skipped))]

    lost = forgotten_refusals(root, rows,
                              fingerprint=(len(lines), len(used)), raw=used)
    if lost:
        raise SystemExit(
            "error: regenerating from this same root would DROP %d measured "
            "refusal(s) the table already holds (%s). A refusal only ever "
            "leaves the table because its own key stopped being resolvable, "
            "which means a generation of the plan is missing from "
            "plan_generations() -- fix that rather than publishing a table "
            "that forgets the measurement it produced. Measuring a "
            "DIFFERENT root is not affected."
            % (len(lost), ", ".join(lost[:4])))
    codes = collections.Counter(row[1] for row in rows if row[0] == "refused")
    header = collections.OrderedDict((
        ("qbxml-version", str(manifest.get("qbxml_version") or "")),
        ("source", source_description(manifest)),
        ("source-lines", str(len(lines))),
        ("source-bytes", str(len(used))),
        ("slices-unplanned", str(unplanned)),
        ("types-with-an-accepted-shape", str(len(accepted_by_type))),
        ("accepted", str(sum(1 for row in rows if row[0] == "accepted"))),
        ("refused", str(sum(1 for row in rows if row[0] == "refused"))),
        ("refused-codes", " ".join("%d=%d" % (code, codes[code])
                                   for code in sorted(codes))),
        # The caveat that keeps "measured accepted" honest: R5's probe
        # converges by dropping the column QuickBooks names, so a FINISHED
        # probe's set is what QuickBooks accepted on its last request, while
        # a `bounded` one stopped without a name it could drop and its set is
        # only a floor. A type measured in that state must not quietly become
        # permanently narrower than it could be, so it is named here and
        # counted in the manifest (`reports.provisional_columns`).
        (_PROVISIONAL_FACT, " ".join(_provisional(phase)) or reports.NO_CHILD),
    ))
    header.update(shape_facts)
    return header, rows


PROSE = (
    "LedgerFerry: which report children QuickBooks accepts PER REPORT TYPE.",
    "",
    "GENERATED by gen_child_validity.py from one extract root's own",
    "report-slices.ndjson. Never hand-edit: the counts in this header are the",
    "integrity check (reports.child_validity() refuses a file that disagrees",
    "with them), and a hand-written row would be a predicted status code --",
    "the one thing this tool never does.",
    "",
    "THIS TABLE SHIPS WITH THE TOOL, not with one extraction. Point the tool",
    "at any company file and it sends the right request first time,",
    "because the two refusal classes are properties of different things:",
    "",
    "  3151 / 3152  QuickBooks' own REPORT ENGINE. \"Cannot use the element X",
    "               in this request\" and \"the enumerated value V may not be",
    "               used in the element E\" say nothing about one company's",
    "               data: a Journal is transactions as entered, so it refuses",
    "               ReportBasis on every file, in every company, at this",
    "               qbXML version, and the 75 column names are the schema's.",
    "               Measured ONCE, baked in, never rediscovered -- which is",
    "               what every user inherits.",
    "  3250         the COMPANY FILE's own switches (multicurrency, advanced",
    "               inventory, workers' comp, barcodes, units of measure).",
    "               That class varies per file, so it is deliberately kept",
    "               OUT of the filter: the request keeps going out every run,",
    "               a disabled feature answers immediately and has no records",
    "               behind it to lose.",
    "",
    "Stamped by qbXML version, never by company. Read only to STOP sending a",
    "child measured as refused for a type, never to claim that an unmeasured",
    "child would be refused -- and since it ships with the tool, a wrong",
    "row is wrong for every user, which is why every row carries",
    "the status code QuickBooks returned and, where it named one, its own",
    "element name.",
    "",
    "Columns: verdict code tier slices type child value",
    "  verdict  accepted | refused",
    "  code     the status code QuickBooks returned (0 on an accepted shape)",
    "  tier     how the row was derived -- see gen_child_validity.py:",
    "           shape, isolated_within_type, isolated_by_sibling_type,",
    "           unattributed (the type is refused in every shape planned, and",
    "           no child can be removed to fix it: child and value are `-`)",
    "  slices   1: the row was observed (supporting slice counts do not ship)",
)


def render(header, rows):
    out = ["# " + line if line else "#" for line in PROSE]
    out += ["# %s: %s" % (name, value) for name, value in header.items()]
    for row in sorted(rows):
        verdict, code, tier, name, child, value = row
        # The slices column says only that the row was OBSERVED (1): how many
        # slices of one company file supported it is that file's own figure
        # and does not ship.
        out.append("%s %d %s %d %s %s %s"
                   % (verdict, code, tier, min(rows[row], 1), name, child,
                      value))
    return "\n".join(out) + "\n"


def write_checked(text, out_path):
    """Write the table only once the tool has accepted it.

    A generated table could hold a row the loader then refuses (for example a
    `refused 3150 unattributed <Type>` row), and every invocation that plans
    reports, `--dry-run` included, would crash on the file this generator had
    just published. So the text is written beside its destination, loaded
    back through exactly what the tool runs at import
    (`reports.child_validity()`, its lookups and `effective_plan()` on them),
    and only then moved into place. A file the tool would refuse is never
    published, and the one on disk is left as it was.
    """
    temp = out_path + ".tmp"
    with open(temp, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(text)
    try:
        rows = reports.child_validity(temp)
        accepted, refused, _shapes = reports._validity_tables(rows)
        # The NEW table's accepted rows too: the precedence rule (a measured
        # acceptance beats a documented "no") reads them, so validating the
        # new refusals against the old table's acceptances would check a
        # plan the tool will never build. Over the whole REGISTRY: the table
        # ships with the tool, so a row that would leave a rendering with no legal
        # shape breaks the plan that asks for it.
        reports.effective_plan(entries=reports.REGISTRY, refused=refused,
                               accepted=accepted)
    except Exception:
        os.remove(temp)
        raise
    os.replace(temp, out_path)


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="generate src/ledgerferry/data/report-child-validity.txt "
                    "from an extract root's report slice sidecar")
    parser.add_argument("root", help="the extract root to measure (read only)")
    parser.add_argument("--out", default=DEFAULT_OUT,
                        help="where to write the table (default %(default)s)")
    parser.add_argument("--shapes", required=True,
                        help="a live shape verification JSON whose NAMED "
                             "answers are added (see shape_evidence), or "
                             "'none' for none")
    args = parser.parse_args(argv)
    if args.shapes == NO_SHAPES:
        args.shapes = None
    for value in (args.root, args.out) + ((args.shapes,) if args.shapes
                                          else ()):
        # The same spelling refusal as extract.py's path flags:
        # a UNC or device path would make Windows resolve and authenticate to
        # that host, and it is refused on its spelling alone.
        if not extract.is_local_path(value):
            raise SystemExit("error: not a plain local path: %s" % value[:60])
    header, rows = measure(args.root, shapes=args.shapes)
    write_checked(render(header, rows), args.out)
    print("wrote %s: %s accepted, %s refused (%s), %s types with an accepted "
          "shape" % (args.out, header["accepted"], header["refused"],
                     header["refused-codes"] or "none",
                     header["types-with-an-accepted-shape"]))
    unclassified = reports.child_validity_errors(
        rows=reports.child_validity(args.out))["unclassified"]
    if unclassified:
        # The loader reads such a code as `unknown` and acts on nothing,
        # which keeps every invocation alive -- and is exactly why it must
        # be loud here, where it enters the table.
        print("WARNING: %d refusal code(s) are not classified in "
              "reports.REFUSAL_CODE_CLASSES and remove nothing from the plan "
              "until they are: %s" % (len(unclassified),
                                      ", ".join(unclassified)))
    if int(header["slices-unplanned"]):
        print("warning: %s recorded keys are in no planned slice of this "
              "root's own grid, so their shapes could not be recomputed and "
              "they contributed nothing" % header["slices-unplanned"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
