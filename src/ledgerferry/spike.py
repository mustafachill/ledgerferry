#!/usr/bin/env python3
"""QuickBooks Desktop read-only spike counter.

Run on Windows, next to QuickBooks Desktop with the company file open. It
reports ONLY metadata (how many records of each type exist, date ranges,
versions, timings, errors) so the real extractor can be sized. It never
reads, prints or stores record content.

The qbXML layer — the request registry, the request builder, both layers of
the read-only guarantee, the response parser and the COM session — lives in
qbxml.py and is shared with the extractor. This module only decides what to
count and how to report it.

Needs Python 3.11+ and pywin32 (imported lazily, only in the COM layer of
qbxml.py, so this module imports, and the tests run, on any platform).
"""

import argparse
import collections
import contextlib
import datetime
import json
import os
import re
import sys
import tempfile
import time

from ledgerferry import __version__
from ledgerferry import paths
from ledgerferry.qbxml import (
    DEFAULT_QBXML,
    DONE_STATUS_TYPES,
    QBXML_VERSION_RE,
    QUERY_REGISTRY,
    QBComError,
    QBError,
    ReadOnlyViolation,
    _clean,
    _hex,
    _message,
    app_name,
    COMPANY_FILE_MISSING,
    COMPANY_FILE_OPEN_HINT,
    COMPANY_FILE_REFUSED,
    ENVIRONMENT_REFUSED,
    company_file_exists_problem,
    company_file_key,
    company_file_mismatch_message,
    company_file_spelling,
    envelope,
    hint_for,
    is_local_path,
    open_first_session,
    open_session,
    query_body,
    service_cause_line,
    service_preflight,
    service_reading,
    validate_outgoing,
)

# The package version: a baseline records the code that counted it, so
# `extract` can tell a baseline taken by an older version (and take a fresh one).
TOOL_VERSION = __version__
TXN_PAGE_SIZE = 500
FIRST_TXN_YEAR = 1990

# ---------------------------------------------------------------------------
# What we count
# ---------------------------------------------------------------------------

Target = collections.namedtuple("Target", "name id_element takes_active family",
                                defaults=(None,))

# What the count asks for, per registry family: the id element to request and
# whether the family's query group takes ActiveStatus (only ListFilter does).
#
# DERIVED from qbxml.QUERY_REGISTRY, not listed by hand, on purpose. The
# spike's counts are the extraction's independent baseline: a type nothing
# counts can never appear in extract.reconcile(), so its record count rests
# on one query instead of two. A family added to the registry either lands
# here or is refused at import (below).
COUNTED_FAMILIES = {
    "list": ("ListID", True),
    "list_without_active": ("ListID", False),
    "transaction": ("TxnID", False),
    "payroll_transaction": ("TxnID", False),
}
# The registry families this tool does not count. `meta` is the environment
# family, and NOT_COUNTED below says why, one type at a time.
UNCOUNTED_FAMILIES = ("meta",)

# A family in neither table stops the import rather than being skipped: the
# whole value of deriving this is that silence is impossible.
for _family in QUERY_REGISTRY:
    if _family not in COUNTED_FAMILIES and _family not in UNCOUNTED_FAMILIES:
        raise AssertionError(
            "qbxml.QUERY_REGISTRY family %r is in neither "
            "spike.COUNTED_FAMILIES nor spike.UNCOUNTED_FAMILIES: decide "
            "whether the spike can count it, and say so" % _family)

COUNT_TARGETS = tuple(
    Target(name, *COUNTED_FAMILIES[family], family=family)
    for family, entries in QUERY_REGISTRY.items()
    if family in COUNTED_FAMILIES
    for name in entries
)

# Every type the extractor reads that this tool CANNOT count, with the reason.
# These are the reconciliation's blind spots, enumerated instead of
# accidental: a type in here has no spike baseline, so extract.reconcile()
# never sees it, in any form, excused or not.
#
# They are all `meta` registry entries (extract.py's `environment` family),
# and the common cause is in qbxml180.xsd: none of the sixteen environment
# query groups declares MaxReturned or ActiveStatus, so the iterator probe
# cannot work, and the ID-only fallback
# (`<XQueryRq><IncludeRetElement>ListID</IncludeRetElement></XQueryRq>`) is
# either invalid or meaningless for each of them. `Template` is not here: it
# is a `list_without_active` registry entry, so it is counted.
NOT_COUNTED = {
    # Not record types. The spike reads both in a step of its own
    # (step_host, step_company), so they are covered, not missing.
    "Host": "the host/product metadata, not records; step_host reads it",
    "Company": "the company record itself; step_company reads its name",
    # Whole-file singletons: one record at most, no id element in the Ret to
    # count by, and no filter to count with. A count of 1 against an
    # extraction of 1 would be a tautology, not an independent baseline.
    "Preferences": "one settings record, no id element in PreferencesRet and "
                   "no list filter in the group; nothing to count",
    "DataExtDef": "the custom-field definitions, no id element in "
                  "DataExtDefRet and no list filter in the group",
    "SalesTaxPayable": "a whole-file singleton (AsOfDate?, "
                       "IncludeRetElement*), no id element in its Ret",
    "CompanyActivity": "a whole-file singleton (IncludeRetElement* only), no "
                       "id element in its Ret",
    # The code QuickBooks refuses EmployeeDefault with is 3231
    # (extract.KNOWN_GAPS); a test checks every code a reason states against
    # the measured ones.
    "EmployeeDefault": "a whole-file singleton (IncludeRetElement* only), no "
                       "id element in EmployeeDefaultRet; also refused 3231",
    # Singletons that cannot carry IncludeRetElement either, so the count
    # shape cannot even be built for them. The first three have no query
    # group at all: their *QueryRqType is an empty sequence with only a
    # requestID attribute (qbxmlops180.xsd), so the request is the bare tag
    # and nothing can be asked of it.
    "AccountTaxLineInfo": "an empty request type -- no query group at all, so "
                          "no IncludeRetElement and the ID-only count query "
                          "is not a valid request",
    "PayrollLastPeriod": "an empty request type -- no query group at all, so "
                         "no IncludeRetElement and the ID-only count query "
                         "is not a valid request",
    "SalesTaxReturn": "an empty request type -- no query group at all, so no "
                      "IncludeRetElement and the ID-only count query is not "
                      "a valid request",
    # Form1099CategoryAccountMappingQuery is FormType? then MappingCategory*
    # in qbXML 18.0. Both are optional, so the bare tag we send is valid.
    "Form1099CategoryAccountMapping": "its group is FormType? then "
                                      "MappingCategory* (18.0), with no "
                                      "IncludeRetElement",
    "BarCode": "its group is BarCodeValue* only, with no IncludeRetElement "
               "and no MaxReturned",
    "Alert": "its group is a required OwnerID and nothing else, with no "
             "IncludeRetElement, so the ID-only count query is not a valid "
             "request",
    # The deletion logs. Both groups start with a REQUIRED repeated
    # *DelType (minOccurs defaults to 1), which count_body does not send, so
    # the count query is an invalid request. And their rows are QuickBooks'
    # own 90-day window rather than a stored record count, so a second
    # reading of the same window would not be an independent baseline.
    "TxnDeleted": "TxnDeletedQuery requires a repeated TxnDelType, which the "
                  "count query does not send; and its rows are QuickBooks' "
                  "90-day deletion window, not a stored record count",
    "ListDeleted": "ListDeletedQuery requires a repeated ListDelType, which "
                   "the count query does not send; and its rows are "
                   "QuickBooks' 90-day deletion window, not a stored record "
                   "count",
    # Requests the extractor sends; these entries say only why this tool has
    # no count of them.
    "TransactionPosting": "the cross-type TransactionQuery's posting pass "
                          "(TransactionPostingStatusFilter Posting), a "
                          "check of the Journal and not a record type: its "
                          "rows are transactions the per-type queries "
                          "already count",
    "Transaction": "the cross-type TransactionQuery: this tool reads it in a "
                   "step of its own (one SummaryOnly row per transaction, "
                   "tallied per TxnType into `transactions`), while the "
                   "extractor asks it for line rows as well "
                   "(TransactionDetailLevelFilter All), so the two answers "
                   "count different rows and neither is a baseline of the "
                   "other",
    "ReceivePaymentToDeposit": "COUNT_TARGETS counts the list and "
                               "transaction families, and this meta request "
                               "has neither shape: its group is "
                               "IncludeRetElement* only, with no MaxReturned "
                               "for the iterator probe, and its rows are one "
                               "per undeposited payment line (TxnLineID), "
                               "which no per-type count equals",
    "BillToPay": "its PayeeEntityRef is REQUIRED, so the extractor asks it "
                 "once per extracted Vendor; there is no unparameterised "
                 "request to count with",
    "ItemAssembliesCanBuild": "its ItemInventoryAssemblyRef and TxnDate are "
                              "both REQUIRED, so the extractor asks it once "
                              "per extracted assembly item; there is no "
                              "unparameterised request to count with",
    "SalesTaxReturnLine": "its TaxAgencyVendorRef is REQUIRED, so the "
                          "extractor asks it once per tax agency named in "
                          "the extracted records; there is no "
                          "unparameterised request to count with",
    "DataEventRecoveryInfo": "its group is a required SubscriberID and "
                             "nothing else, with no IncludeRetElement, so the "
                             "ID-only count query is not a valid request",
    "DataEventSubscription": "its group is a required SubscriberID and "
                             "nothing else, with no IncludeRetElement, so the "
                             "ID-only count query is not a valid request",
    "UIEventSubscription": "its group is a required SubscriberID and nothing "
                           "else, with no IncludeRetElement, so the ID-only "
                           "count query is not a valid request",
    "UIExtensionSubscription": "its group is a required SubscriberID and "
                               "nothing else, with no IncludeRetElement, so "
                               "the ID-only count query is not a valid "
                               "request",
}


# ---------------------------------------------------------------------------
# The request bodies this tool needs (built by qbxml.query_body)
# ---------------------------------------------------------------------------

# The family whose count is taken in the EXTRACTOR's shape, without
# `IncludeRetElement`. With `<IncludeRetElement>TxnID</IncludeRetElement>`
# QuickBooks can answer PaycheckQueryRq with status 0 and no Ret at all
# (count 0), while the extractor's request (no IncludeRetElement) gets the
# records and the TransactionQuery tally agrees with it. A baseline taken in
# another shape than the extraction counts another thing, so this family is
# counted the way it is read, and the count is checked against the tally
# (`payroll_count_errors`).
COUNT_WITHOUT_INCLUDE_FAMILIES = ("payroll_transaction",)


def count_body(target, iterator):
    """The iterator probe (MaxReturned 1) or the plain ID-only query.

    DoneStatus is sent wherever the query group declares it (today: ToDo
    only, qbxml.DONE_STATUS_TYPES), for the same reason ActiveStatus is sent
    everywhere ListFilter offers it: its documented default is NotDoneOnly,
    so a count taken without it counts only the to-dos that are not done.
    The extractor sends it too (extract._list_targets), and that is the point
    -- the spike's numbers are the extraction's baseline, so a baseline that
    stayed narrow while the extraction widened would turn a correct, more
    complete extraction into a count mismatch that fails the run.
    """
    done_status = "All" if target.name in DONE_STATUS_TYPES else None
    include = (() if target.family in COUNT_WITHOUT_INCLUDE_FAMILIES
               else (target.id_element,))
    if iterator:
        return query_body(
            target.name, iterator="Start", max_returned=1,
            active_all=target.takes_active, done_status=done_status,
            include=include)
    return query_body(
        target.name, active_all=target.takes_active,
        done_status=done_status, include=include)


# The `TxnType` TransactionQuery tallies each payroll-family query's records
# under: the enumeration of `TxnType` in qbxml180.xsd spells two of them
# differently from the query, and has no value at all for
# PayrollPriorPayment -- None: not comparable, named.
TALLY_TXN_TYPE = {
    "Paycheck": "Paycheck",
    "PayrollLiabilityCheck": "PayrollLiabilityCheck",
    "PayrollLiabilityAdjustment": "LiabilityAdjustment",
    "PayrollYearToDateAdjustment": "YTDAdjustment",
    "PayrollPriorPayment": None,
}


def tally_txn_type(name):
    """The TxnType the tally counts query `name`'s records under, or None
    when the enumeration has none. Outside the payroll family the TxnType
    is spelled like the query (Bill, Check, ...)."""
    return TALLY_TXN_TYPE[name] if name in TALLY_TXN_TYPE else name


def tally_by_query(transactions):
    """The TransactionQuery tally (keyed by `TxnType`) re-keyed by query
    name: `LiabilityAdjustment` -> PayrollLiabilityAdjustment,
    `YTDAdjustment` -> PayrollYearToDateAdjustment, every other key as it
    is. The one inverse of `TALLY_TXN_TYPE` its readers share."""
    query_of = {txn_type: name for name, txn_type in TALLY_TXN_TYPE.items()
                if txn_type is not None and txn_type != name}
    return {query_of.get(key, key): value
            for key, value in transactions.items()}


def payroll_count_errors(counts, transactions):
    """One error entry per counted type of `COUNT_WITHOUT_INCLUDE_FAMILIES`
    whose own count disagrees with the TransactionQuery tally.

    Two independent counts of the same transactions that disagree are a
    finding, never a silent pick of one: the baseline keeps its own count
    and the run records the disagreement (counts only)."""
    errors = []
    for target in COUNT_TARGETS:
        if target.family not in COUNT_WITHOUT_INCLUDE_FAMILIES:
            continue
        entry = counts.get(target.name) or {}
        count = entry.get("count")
        if entry.get("method") == "error" or not isinstance(count, int):
            continue
        txn_type = tally_txn_type(target.name)
        if txn_type is None:
            if count:
                errors.append(_error(
                    "count:" + target.name,
                    message="the %s count (%d) has no TxnType in "
                            "TransactionQuery's tally to be compared with"
                            % (entry.get("method"), count)))
            continue
        tally = (transactions.get(txn_type) or {}).get("count") or 0
        if count != tally:
            errors.append(_error(
                "count:" + target.name,
                message="the %s count (%d) disagrees with TransactionQuery's "
                        "tally (%d) for TxnType %s"
                        % (entry.get("method"), count, tally, txn_type)))
    return errors


# A data-bearing child of the cross-type TransactionQuery that this tool
# deliberately does not send, with its reason. It is the under-claim
# counterpart of extract's CHILDREN_NOT_ASKED_FOR. It lives HERE because the
# reason is about what a COUNT baseline must be, not about record
# completeness: the extractor does send TransactionQueryRq, with
# TransactionDetailLevelFilter All (extract.TRANSACTION_DETAIL_LEVEL), and
# stores the line rows as data; only this tool's count baseline stays at the
# default. (extract's table is asserted to name only children an extractor
# target's group declares, so an entry for this one would be stale there.)
#
# In qbxml180.xsd, and in Intuit's own doc/qbxmlops180.xml, which prints
# `SummaryOnly [DEFAULT]`:
#   TransactionDetailLevelFilter  default="SummaryOnly",
#                                 enumeration All | SummaryOnly |
#                                 AllExceptSummary
# By the data-bearing rule the capability gate applies (a declared default,
# an enumeration containing "All", and a default that is not "All") this
# child IS data-bearing, and it is the only one of TransactionFilter's three
# status children that is: TransactionPostingStatusFilter and
# TransactionPaidStatusFilter both default to `Either`, which is their own
# widest value, so omitting them already asks for everything.
#
# It stays unsent anyway, and the reason is the tally's job. `TransactionRet`
# declares an optional `TxnLineID` beside its `TxnID` (both minOccurs="0"),
# so the three values distinguish one row per transaction from one row per
# LINE -- which means `All` would make the tally COUNT LINES as well as
# transactions. That mapping is an inference from the Ret's shape, not a
# measurement of QuickBooks' behaviour, and the decision does not need it:
# this request exists only to be an independent per-type COUNT that
# extract.reconcile() compares against the per-type reads, so a wider answer
# here would not find one more record -- it would manufacture a mismatch on
# every transaction type at once. TransactionQuery may return more than one
# row per transaction, and inflating it on purpose would make that worse.
#
# If a future change does send it, test_the_tally_does_not_ask_for_line_level
# _rows fails and this reason has to be revisited rather than rediscovered.
TALLY_CHILDREN_NOT_ASKED_FOR = {
    "TransactionDetailLevelFilter":
        "default=\"SummaryOnly\" (qbxml180.xsd and doc/qbxmlops180.xml), so "
        "it is data-bearing by the capability gate's own rule -- but this "
        "request is only a per-type COUNT baseline for extract.reconcile(), "
        "and TransactionRet carries an optional TxnLineID beside TxnID, so "
        "a wider value would count lines as well as transactions and "
        "manufacture a mismatch on every transaction type instead of "
        "finding a record. The line rows are not lost by this: the "
        "extractor sends the same request with All and stores them "
        "(extract.TRANSACTION_DETAIL_LEVEL)",
}


def txn_body(mode, iterator_id=None, year=None):
    """TransactionQueryRq: mode 'Start' / 'Continue' / 'Stop' (iterator) or 'year'."""
    if mode == "year":
        filters = (
            "<TransactionDateRangeFilter><FromTxnDate>%d-01-01</FromTxnDate>"
            "<ToTxnDate>%d-12-31</ToTxnDate></TransactionDateRangeFilter>"
            % (year, year))
        return query_body("Transaction", filters=filters,
                          include=("TxnType", "TxnDate"))
    if mode == "Stop":
        return query_body("Transaction", iterator="Stop", iterator_id=iterator_id)
    return query_body(
        "Transaction", iterator=mode, iterator_id=iterator_id,
        max_returned=TXN_PAGE_SIZE, include=("TxnType", "TxnDate"))


# ---------------------------------------------------------------------------
# Steps
# ---------------------------------------------------------------------------

def _error(step, exc=None, message=None):
    return {
        "step": step,
        "hresult": _hex(exc.hresult) if isinstance(exc, QBComError) and exc.hresult is not None else None,
        "message": _message(message if message is not None else exc),
    }


_HOST_FIELDS = {
    "ProductName": "product_name", "MajorVersion": "major_version",
    "MinorVersion": "minor_version", "Country": "country",
    "QBFileMode": "qb_file_mode",
}


def step_host(session):
    rs = session.call(query_body("Host"), "HostQueryRs")
    if rs.status_code != 0 or not rs.rets:
        raise QBError("HostQuery status %s: %s" % (rs.status_code, rs.message))
    ret = rs.rets[0]
    host = {}
    for tag, key in _HOST_FIELDS.items():
        value = ret.findtext(tag)
        if value is not None:
            value = _clean(value)
            host[key] = int(value) if value.isdigit() else value
    versions = [_clean(e.text) for e in ret.findall("SupportedQBXMLVersion")]
    host["supported_qbxml_versions"] = [v for v in versions if QBXML_VERSION_RE.match(v)]
    auto = ret.findtext("IsAutomaticLogin")
    if auto is not None:
        host["is_automatic_login"] = auto.strip().lower() == "true"
    return host


def negotiate_qbxml(host, requested=None):
    """The qbXML version to speak: the pinned one, else the highest the host
    reports, else DEFAULT_QBXML.

    Shared with the extractor (`extract.Extractor.negotiate_version` calls
    this), on purpose: the spike's counts are the extraction's baseline, so
    if the two negotiated differently the baseline and the extraction would
    speak different qbXML versions. A type whose row count or field set
    differs between versions would then show up as a reconciliation mismatch
    that is not a gap -- corrupting the signal the whole design exists to
    make trustworthy.
    """
    if requested:
        return requested
    supported = [v for v in (host or {}).get("supported_qbxml_versions", [])
                 if QBXML_VERSION_RE.match(str(v))]
    if not supported:
        return DEFAULT_QBXML
    return max(supported, key=lambda v: tuple(int(p) for p in v.split(".")))


def step_company(session):
    """CompanyName only; nothing else of the response is kept."""
    rs = session.call(query_body("Company"), "CompanyQueryRs")
    if rs.status_code != 0 or not rs.rets:
        raise QBError("CompanyQuery status %s: %s" % (rs.status_code, rs.message))
    return _clean(rs.rets[0].findtext("CompanyName")) or None


def _iterator_usable(rs):
    """status 1 = no matching objects; status 0 only when QuickBooks really
    honoured the iterator (it reports iteratorRemainingCount); otherwise
    MaxReturned 1 would silently cap the count at 1."""
    if rs.status_code == 1:
        return True
    return rs.status_code == 0 and (rs.remaining is not None or not rs.rets)


def count_target(session, target):
    started = time.monotonic()
    rs_tag = target.name + "QueryRs"
    entry = {
        "method": "error", "count": None, "seconds": 0.0,
        "statusCode": None, "statusSeverity": None, "statusMessage": None,
    }

    def fill(rs):
        entry.update(statusCode=rs.status_code, statusSeverity=rs.severity,
                     statusMessage=rs.message)

    def failed(exc):
        entry["statusMessage"] = _message(exc)
        if isinstance(exc, QBComError) and exc.hresult is not None:
            entry["hresult"] = _hex(exc.hresult)

    try:
        rs = session.call(count_body(target, True), rs_tag)
    except QBError as exc:
        failed(exc)
        rs = None  # parse/unsupported failure: fall back to the ID query
    if rs is not None and _iterator_usable(rs):
        fill(rs)
        # status 1 has no Rets and no remaining count: 0 + 0.
        entry.update(method="iterator", count=len(rs.rets) + (rs.remaining or 0))
        if rs.remaining:
            session.stop_iterator(target.name, rs.iterator_id)
    else:
        try:
            rs = session.call(count_body(target, False), rs_tag)
        except QBError as exc:
            failed(exc)
        else:
            entry.pop("hresult", None)
            fill(rs)
            if rs.status_code in (0, 1):
                entry.update(method="ids", count=len(rs.rets))
    entry["seconds"] = round(time.monotonic() - started, 3)
    return entry


# `\Z`, not `$`: `$` also matches before a trailing newline, so a date with a
# trailing newline would pass; qbxml.py anchors the same way.
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}\Z")
_TXN_TYPE_RE = re.compile(r"^[A-Za-z]{1,40}\Z")


def _tally(agg, rets):
    done = 0
    for ret in rets:
        if ret.tag != "TransactionRet":
            continue
        txn_type = (ret.findtext("TxnType") or "").strip()
        if not _TXN_TYPE_RE.match(txn_type):
            txn_type = "Unknown"
        slot = agg.setdefault(txn_type, {"count": 0, "min_date": None, "max_date": None})
        slot["count"] += 1
        date = (ret.findtext("TxnDate") or "").strip()
        if _DATE_RE.match(date):
            if slot["min_date"] is None or date < slot["min_date"]:
                slot["min_date"] = date
            if slot["max_date"] is None or date > slot["max_date"]:
                slot["max_date"] = date
        done += 1
    return done


def step_transactions(session, last_year, say):
    """Aggregate TransactionQuery per TxnType. Returns (agg, total, errors)."""
    agg, errors, total = {}, [], 0
    try:
        rs = session.call(txn_body("Start"), "TransactionQueryRs")
    except QBError as exc:
        rs = None
        start_error = _error("transactions", exc)
    else:
        start_error = _error(
            "transactions", message="status %s: %s" % (rs.status_code, rs.message))

    if rs is not None and _iterator_usable(rs):
        total += _tally(agg, rs.rets)
        say("%d processed" % total)
        iterator_id = rs.iterator_id
        remaining = rs.remaining or 0
        while remaining > 0:
            if not iterator_id:
                errors.append(_error("transactions", message="iterator returned no iteratorID"))
                break
            try:
                rs = session.call(txn_body("Continue", iterator_id), "TransactionQueryRs")
            except QBError as exc:
                errors.append(_error("transactions", exc))
                break
            if rs.status_code != 0 or not rs.rets:
                errors.append(_error(
                    "transactions",
                    message="Continue status %s with %d records, %d remaining"
                            % (rs.status_code, len(rs.rets), remaining)))
                break
            total += _tally(agg, rs.rets)
            say("%d processed" % total)
            iterator_id = rs.iterator_id or iterator_id
            remaining = rs.remaining or 0
        if remaining > 0:  # left the loop early: close the iterator
            session.stop_iterator("Transaction", iterator_id)
        return agg, total, errors

    # Iterator unsupported: one plain query per year.
    failed, first_failure = 0, None
    years = range(FIRST_TXN_YEAR, last_year + 1)
    for year in years:
        try:
            rs = session.call(txn_body("year", year=year), "TransactionQueryRs")
            if rs.status_code not in (0, 1):
                raise QBError("status %s: %s" % (rs.status_code, rs.message))
        except QBError as exc:
            failed += 1
            first_failure = first_failure or _message(exc)
            continue
        total += _tally(agg, rs.rets)
        say("%d processed" % total)
    if failed:
        errors.append(_error(
            "transactions",
            message="iterator failed (%s); %d of %d year queries failed (first: %s)"
                    % (start_error["message"], failed, len(years), first_failure)))
    return agg, total, errors


# ---------------------------------------------------------------------------
# Attachments probe (paths, file counts, bytes; never file names)
# ---------------------------------------------------------------------------

def default_public_root():
    return os.environ.get("PUBLIC") or r"C:\Users\Public"


def _file_name(path):
    """Last component of a Windows or native path (no pywin32/os dependency)."""
    return re.split(r"[\\/]", path or "")[-1]


def _folder_names(company_file):
    """The exact (lowercase) folder names that count as attachments/documents."""
    stem = os.path.splitext(_file_name(company_file))[0].lower()
    names = {"attach", "doc", "docs"}
    if stem:
        names |= {stem + " - attach", stem + " - doc"}
    return names


def _listdir(path):
    try:
        return sorted(os.listdir(path))
    except OSError:
        return []


def _is_real_dir(path):
    return os.path.isdir(path) and not os.path.islink(path)


def _find_under(root, depth, names):
    found = []

    def walk(directory, level):
        for name in _listdir(directory):
            full = os.path.join(directory, name)
            if not _is_real_dir(full):
                continue
            if name.lower() in names:
                found.append(full)
            elif level < depth:
                walk(full, level + 1)

    walk(root, 1)
    return found


def _measure(directory):
    files = total = 0
    for dirpath, _dirs, names in os.walk(directory):
        for name in names:
            files += 1
            with contextlib.suppress(OSError):
                total += os.lstat(os.path.join(dirpath, name)).st_size
    return files, total


def _relative(path, base, prefix=""):
    return prefix + os.path.relpath(path, base).replace(os.sep, "/")


def probe_attachments(company_file, public_root=None):
    """Attachment/document folders: exact names only. Paths are stored
    relative to the company folder, or as PUBLIC/<relative to the public
    root>; never absolute, never file names."""
    names = _folder_names(company_file)
    candidates = []  # (full path, stored path)
    if company_file:
        parent = os.path.dirname(company_file)
        for name in _listdir(parent):
            full = os.path.join(parent, name)
            if _is_real_dir(full) and name.lower() in names:
                candidates.append((full, _relative(full, parent)))
    public = public_root or default_public_root()
    root = os.path.join(public, "Documents", "Intuit", "QuickBooks")
    for full in _find_under(root, 5, names):
        candidates.append((full, _relative(full, public, "PUBLIC/")))
    seen, result = set(), []
    for full, stored in candidates:
        key = os.path.normcase(os.path.realpath(full))
        if key in seen:
            continue
        seen.add(key)
        files, size = _measure(full)
        result.append({"path": stored, "files": files, "total_bytes": size})
    return result


# ---------------------------------------------------------------------------
# Result schema and writer
# ---------------------------------------------------------------------------

SCALAR = "scalar"
_COUNT_ENTRY = {
    "method": SCALAR, "count": SCALAR, "seconds": SCALAR,
    "statusCode": SCALAR, "statusSeverity": SCALAR, "statusMessage": SCALAR,
    # Only on an error with no status code: the COM error's HRESULT, so a
    # reader can tell a parse error (QuickBooks answered) from a transport
    # failure (it did not).
    "hresult": SCALAR,
}
SCHEMA = {
    "tool_version": SCALAR,
    "started_at": SCALAR,
    "finished_at": SCALAR,
    "seconds_total": SCALAR,
    "qbxml_version": SCALAR,
    "qbxml_requested": SCALAR,
    "host": {
        "product_name": SCALAR, "major_version": SCALAR,
        "minor_version": SCALAR, "country": SCALAR, "qb_file_mode": SCALAR,
        "is_automatic_login": SCALAR,
        "supported_qbxml_versions": ("list", SCALAR),
    },
    "company_name": SCALAR,
    "company_file": {"path": SCALAR, "size_bytes": SCALAR},
    "counts": ("map", _COUNT_ENTRY),
    "transactions": ("map", {"count": SCALAR, "min_date": SCALAR, "max_date": SCALAR}),
    "transactions_total": SCALAR,
    "attachments_probe": ("list", {"path": SCALAR, "files": SCALAR, "total_bytes": SCALAR}),
    "errors": ("list", {"step": SCALAR, "hresult": SCALAR, "message": SCALAR}),
}
# `\Z` for the reason given at _DATE_RE: a key with a trailing newline is not a key.
_MAP_KEY_RE = re.compile(r"^[A-Za-z0-9_]{1,60}\Z")


class SchemaError(Exception):
    pass


def _check(value, schema, where):
    if schema == SCALAR:
        if not isinstance(value, (str, int, float, bool, type(None))):
            raise SchemaError("%s: not a scalar" % where)
    elif isinstance(schema, dict):
        if not isinstance(value, dict):
            raise SchemaError("%s: expected an object" % where)
        for key, sub in value.items():
            if key not in schema:
                raise SchemaError("%s: key not in schema: %s" % (where, key))
            _check(sub, schema[key], where + "." + key)
    elif schema[0] == "list":
        if not isinstance(value, list):
            raise SchemaError("%s: expected a list" % where)
        for i, item in enumerate(value):
            _check(item, schema[1], "%s[%d]" % (where, i))
    else:  # map
        if not isinstance(value, dict):
            raise SchemaError("%s: expected an object" % where)
        for key, sub in value.items():
            if not isinstance(key, str) or not _MAP_KEY_RE.match(key):
                raise SchemaError("%s: bad key" % where)
            _check(sub, schema[1], where + "." + key)


def validate_result(result):
    _check(result, SCHEMA, "result")


def write_result(result, path):
    validate_result(result)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(result, handle, indent=2)
        handle.write("\n")


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------

def _now():
    return datetime.datetime.now().astimezone().isoformat(timespec="seconds")


def say_line(text):
    """Print one progress line of the count and flush it, so a reader on
    the other end of a pipe (the window) sees it now, not when a buffer
    fills."""
    print(text, flush=True)


def run(session, company_file, qbxml=None, public_root=None, last_year=None,
        say=say_line):
    """Count everything and return the result.

    `qbxml` is the version the caller PINNED, or None to negotiate. The host
    query goes out at whatever version the session was opened with (it has to:
    the host is what tells us the supported list), and every request after it
    at the negotiated version -- the same two-step the extractor does.
    """
    started_at = _now()
    started = time.monotonic()
    last_year = last_year or datetime.date.today().year
    errors = []

    say("[host]")
    host = {}
    try:
        host = step_host(session)
    except QBError as exc:
        errors.append(_error("host", exc))

    # Everything below this line speaks the negotiated version, and the
    # result records it, so the baseline says which QuickBooks it describes.
    version = negotiate_qbxml(host, qbxml)
    session.qbxml = version
    say("[qbxml] %s" % version)

    say("[company]")
    company_name = None
    try:
        company_name = step_company(session)
    except QBError as exc:
        errors.append(_error("company", exc))

    counts = {}
    for target in COUNT_TARGETS:
        entry = count_target(session, target)
        counts[target.name] = entry
        if entry["method"] == "error":
            errors.append(_error(
                "count:" + target.name,
                message="status %s: %s" % (entry["statusCode"], entry["statusMessage"])))
        say("[count] %s: %s (%s, %ss)" % (
            target.name, entry["count"], entry["method"], entry["seconds"]))

    say("[transactions]")
    agg, total, txn_errors = step_transactions(session, last_year, say)
    errors += txn_errors
    # Only when the tally itself was read whole: an unfinished tally has
    # its own error entry and is no measure to disagree with.
    if not txn_errors:
        errors += payroll_count_errors(counts, agg)

    say("[attachments]")
    try:
        size = os.path.getsize(company_file)
    except (OSError, TypeError):
        size = None
    probe = probe_attachments(company_file, public_root)
    say("%d director%s" % (len(probe), "y" if len(probe) == 1 else "ies"))

    return {
        "tool_version": TOOL_VERSION,
        "started_at": started_at,
        "finished_at": _now(),
        "seconds_total": round(time.monotonic() - started, 1),
        # What was spoken, and what was asked for: `qbxml_requested` is null
        # on a negotiated run and the pinned value on a `--qbxml` run, so the
        # file says whether the version was chosen or imposed.
        "qbxml_version": version,
        "qbxml_requested": qbxml,
        "host": host,
        "company_name": company_name,
        "company_file": {"path": _file_name(company_file) or None, "size_bytes": size},
        "counts": counts,
        "transactions": {k: agg[k] for k in sorted(agg)},
        "transactions_total": total,
        "attachments_probe": probe,
        "errors": errors,
    }


def dry_run_requests(qbxml, year=None):
    """(label, full request XML) for everything the tool can send."""
    year = year or datetime.date.today().year
    items = [
        ("host", query_body("Host")),
        ("company", query_body("Company")),
    ]
    for target in COUNT_TARGETS:
        items.append(("count %s (iterator)" % target.name, count_body(target, True)))
        items.append(("count %s (ids fallback)" % target.name, count_body(target, False)))
    items.append(("count Customer (iterator stop)", query_body(
        "Customer", iterator="Stop", iterator_id="ITERATOR-ID-FROM-START")))
    items += [
        ("transactions (start)", txn_body("Start")),
        ("transactions (continue)", txn_body("Continue", "ITERATOR-ID-FROM-START")),
        ("transactions (stop)", txn_body("Stop", "ITERATOR-ID-FROM-START")),
        ("transactions (year fallback)", txn_body("year", year=year)),
    ]
    return [(label, envelope(qbxml, body)) for label, body in items]


def _qbxml_arg(value):
    if not QBXML_VERSION_RE.match(value):
        raise argparse.ArgumentTypeError("expected like 13.0")
    return value


def out_refusal(path):
    """The message for an --out value that is not a plain local path, or None.

    The same rule, and the same helper, as the extractor's path flags: a
    device path (`\\\\?\\...`) or a UNC share (`\\\\host\\share\\...`) is
    judged on its spelling alone, before the filesystem is touched, because
    `os.makedirs` / `tempfile` on such a value would make Windows resolve and
    authenticate to that host (this machine's account name, domain and an
    NTLMv2 response).
    """
    if is_local_path(path):
        return None
    return ("%s is not a plain local path (X:\\...). --out is created and "
            "written, and a device path (\\\\?\\...) or a UNC share "
            "(\\\\host\\share\\...) would make Windows resolve and "
            "authenticate to that host before this tool wrote one byte. Pass "
            "a plain local path." % path)


def _dir_problem(path):
    """None when the output directory exists (or was created) and a file can
    be made in it, else the exception's TYPE NAME: the reason is returned, not
    swallowed, so the caller says why it is falling back. The text of
    the error is not kept; it can quote the path."""
    try:
        directory = os.path.dirname(os.path.abspath(path))
        os.makedirs(directory, exist_ok=True)
        with tempfile.TemporaryFile(dir=directory):
            pass
        return None
    except OSError as exc:
        return type(exc).__name__


def _default_out():
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M")
    return os.path.join(paths.baselines_dir(), "spike-%s.json" % stamp)


def main(argv=None, processor=None, service=None):
    """`service` is the test seam for QBCFMonitorService's state: a
    no-argument callable returning the Windows state number; None reads the
    real service manager, read-only."""
    parser = argparse.ArgumentParser(
        description="Read-only QuickBooks Desktop record counter (metadata only).")
    # Default None, not DEFAULT_QBXML: None means "negotiate the highest the
    # host reports" (so the baseline speaks the same version as the
    # extraction), and a value is a pin. --dry-run cannot negotiate, because
    # negotiating means asking the host, so it prints at DEFAULT_QBXML.
    parser.add_argument("--qbxml", type=_qbxml_arg, default=None,
                        help="pin the qbXML version (default: the highest the "
                             "host reports; --dry-run prints at %s)"
                             % DEFAULT_QBXML)
    parser.add_argument("--out", help="result JSON path (default %s)"
                        % os.path.join(paths.baselines_dir(), "spike-<time>.json"))
    parser.add_argument("--company-file", dest="company_file", metavar="PATH",
                        help="the company file (.QBW) the session opens, as a "
                             "plain absolute local path (forward slashes are "
                             "fine). With QuickBooks closed, BeginSession on "
                             "a path starts it in the background (unattended "
                             "mode, admin-authorized). Without it the session "
                             "opens the file QuickBooks has open. A "
                             "QuickBooks that reports a different file open "
                             "is refused before anything is counted")
    parser.add_argument("--dry-run", action="store_true",
                        help="print the requests that would be sent; no QuickBooks, no COM")
    args = parser.parse_args(argv)

    if args.dry_run:
        for label, xml in dry_run_requests(args.qbxml or DEFAULT_QBXML):
            validate_outgoing(xml)
            print("-- %s" % label)
            print(xml)
        return 0

    # An unusable LEDGERFERRY_APP_NAME is a usage error (exit 2), refused
    # before anything else.
    app, refusal = app_name()
    if refusal:
        print("error: %s" % refusal, file=sys.stderr)
        return 2

    # The spelling refusal first and alone (exit 5), then the existence probe
    # (exit 2): both before the COM connection, and neither touches the
    # filesystem for a spelling that is refused (qbxml.company_file_spelling).
    if args.out is not None:
        refusal = out_refusal(args.out)
        if refusal:
            print("error: %s" % refusal, file=sys.stderr)
            return COMPANY_FILE_REFUSED
    company_file_arg = ""
    if args.company_file is not None:
        company_file_arg, refusal = company_file_spelling(args.company_file)
        if refusal:
            print("error: %s" % refusal, file=sys.stderr)
            return COMPANY_FILE_REFUSED
        problem = company_file_exists_problem(company_file_arg)
        if problem:
            print("error: %s" % problem, file=sys.stderr)
            return COMPANY_FILE_MISSING

    # A stopped QBCFMonitorService makes every unattended open fail. It is an
    # environment problem (exit 4), refused before the first COM call; an
    # unreadable state proceeds with one line.
    refusal, note = service_preflight(service)
    if refusal:
        print("error: %s" % refusal, file=sys.stderr)
        return ENVIRONMENT_REFUSED
    if note:
        print(note)

    out = args.out or _default_out()
    fallback = _default_out()
    problem = _dir_problem(out)
    if problem:
        print("warning: cannot write to %s (%s); using %s"
              % (out, problem, fallback))
        out = fallback
        problem = _dir_problem(out)
        if problem:
            print("error: no writable output directory (%s)" % problem,
                  file=sys.stderr)
            return 1
    print("app: %s" % app)
    try:
        # The session opens at the pinned version or DEFAULT_QBXML; run()
        # switches it to the negotiated one after the host query.
        # The path first, then "" (qbxml.first_open_paths: a QuickBooks that
        # already has the file open refuses the path and opens it for "").
        with open_first_session(args.qbxml or DEFAULT_QBXML, processor,
                                company_file_arg) as (session, company_file):
            # The named file is the file that must be open. "" (the second
            # try) opens whatever is open, and BeginSession with a path while
            # a different file is open is unmeasured, so this does not rely
            # on QuickBooks refusing: nothing has been counted yet, and the
            # paths stay out of the message.
            if (company_file_arg and company_file_key(company_file)
                    != company_file_key(company_file_arg)):
                print("error: %s" % company_file_mismatch_message(
                    "--company-file"), file=sys.stderr)
                return COMPANY_FILE_REFUSED
            result = run(session, company_file, args.qbxml)
    except ReadOnlyViolation as exc:
        print("error: read-only check refused a request: %s" % exc, file=sys.stderr)
        return 3
    except QBError as exc:
        print("error: could not talk to QuickBooks: %s" % exc, file=sys.stderr)
        # The run is already failing; re-reading the service names the cause
        # when it is the stopped service.
        cause = service_cause_line(*service_reading(service))
        if cause:
            print("cause: %s" % cause, file=sys.stderr)
        print("hint: %s" % (COMPANY_FILE_OPEN_HINT if company_file_arg
                            else hint_for(exc)), file=sys.stderr)
        return 1
    for target in (out, fallback) if out != fallback else (out,):
        try:
            write_result(result, target)
        except (OSError, SchemaError) as exc:
            print("warning: could not write %s (%s)" % (target, type(exc).__name__))
            continue
        print("wrote %s (%d error entries)" % (target, len(result["errors"])))
        return 0
    print("error: result could not be written", file=sys.stderr)
    return 1


if __name__ == "__main__":
    sys.exit(main())
