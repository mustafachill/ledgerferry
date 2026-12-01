#!/usr/bin/env python3
"""Full read-only extractor for QuickBooks Desktop.

`spike.py` counts records. This tool reads the records themselves — every
list, every transaction, with all fields, line items, linked transactions and
custom fields — and writes them OUTSIDE this repository, resumably.

It then makes its own completeness claim checkable, two ways: against the
spike's independent counts (`reconcile`, per type, into `manifest.json`), and
against QuickBooks' own summary reports (`reports/`, the figures an import of
the extract can be verified against). `--reports-only ROOT` does both on an
extract root that already exists, without re-reading one record.

The qbXML layer (request registry, request builder, both layers of the
read-only guarantee, response parser, COM session) lives in `qbxml.py` and is
shared with `spike.py`. This module only decides what to read, how to slice
it, where to put it and what may be printed.

Where record content may go
---------------------------
Only into files under the extract root: `raw/`, `json/`, `reports/` and
`attachments/`. stdout, stderr and `manifest.json` carry type names, slice
labels, counts, seconds, status codes and redacted messages only — the
`Printer` class has no method that takes free text, and `manifest.json` is
checked against `MANIFEST_SCHEMA` before it is written.

Exit codes
----------
0 clean run; 1 something needs a human — an unexpected error entry, a count
mismatch, a type the spike counted and the extraction missed, or an
unrestricted run that verified nothing (no baseline to reconcile against, or
every report skipped: see unverified_claims) (QuickBooks
unreachable is also 1; one of the five known gaps alone is 0); 2 bad
arguments; 3 a request failed the read-only check; 4 the environment is not
fit to connect: the Windows integrity level of this process and of QuickBooks
differ, or the Windows service QBCFMonitorService is stopped (read, never
started); 5 the resolved extract root
is inside this repository.

Needs Python 3.11+ and pywin32 (imported lazily, only in `qbxml.py`'s COM
layer, so this module imports and the tests run without QuickBooks).
On this machine Python is `py -3.12`.
"""

import argparse
import bisect
import calendar
import collections
import contextlib
import ctypes
import datetime
import functools
import glob
import gzip
import hashlib
import json
import os
import re
import stat
import subprocess
import sys
import threading
import time
from xml.sax.saxutils import escape

from ledgerferry import crosscheck
from ledgerferry import paths
from ledgerferry import qbxml
from ledgerferry import report_requests
from ledgerferry import reports
from ledgerferry import spike
from ledgerferry.qbxml import (
    DEFAULT_QBXML,
    LIST_TYPES,
    LIST_TYPES_WITHOUT_ACTIVE,
    PAYROLL_TXN_TYPES,
    QBXML_VERSION_RE,
    TXN_TYPES,
    QBComError,
    QBError,
    ReadOnlyViolation,
    _LOCAL_DRIVE_RE,
    _int_or_none,
    _message,
    company_file_exists_problem,
    company_file_key,
    company_file_mismatch_message,
    company_file_spelling,
    envelope,
    envelope_for,
    hint_for,
    is_local_path,
    open_session,
    parse_response,
    query_body,
    resolve_path,
    validate_outgoing,
)

TOOL_VERSION = spike.TOOL_VERSION
# The package's own directory: where the repository guard below starts
# looking for a git working tree (a source checkout). Nothing is read from it.
HERE = os.path.dirname(os.path.abspath(__file__))

LIST_PAGE_SIZE = 500
TXN_PAGE_SIZE = 100
MAX_SLICE_ATTEMPTS = 3        # a dead session costs one attempt
SLICE_WIDEN_YEARS = 1         # widen a spike date range by a year each side
FALLBACK_QBXML = DEFAULT_QBXML  # the version a parse error falls back to
PARSE_ERROR_HRESULT = 0x80040400  # "found an error when parsing the XML"
DEFAULT_ROOT = paths.default_extract_parent()
COPY_CHUNK = 1 << 20

# How `manifest.json`, `checkpoint.json` and `reports/<key>.json` are written:
# compact, no indentation. The argument and the measurements are in
# `write_json_atomic`'s docstring; the short version is 7.5x faster and 2.3x
# smaller on a large payload, for files nothing hand-edits and every reader
# loads with `json.load`.
JSON_SEPARATORS = (",", ":")

# gzip level for the stored raw responses (`Store.write_raw`). Python's
# implicit default is 9; the measured curve says 9 is the wrong end of it.
#
# Measured on a large raw page (48 columns x 8,165 rows, 1.79 MB):
#
#   level 1   0.0085 s   234.9 KB        level 6   0.0131 s   154.8 KB
#   level 3   0.0088 s   201.9 KB        level 9   0.0848 s   148.1 KB
#
# So **6** -- zlib's own default -- is where the trade sits: it keeps 95.5% of
# level 9's compression (+4.5% bytes, against +58% at level 1) for 15% of its
# time, i.e. ~88% of the whole available time win. Level 1 buys the last ~12%
# of the time and costs ~45% more bytes on a root that can reach gigabytes
# and is pushed to a data repository, which is the worse half of the trade:
# the bottleneck of a run is QuickBooks, never the compressor.
#
# Determinism does not depend on the level: `mtime=0` is what makes a page
# reproducible, and the `sha256` recorded for a page is taken over the
# RESPONSE TEXT, not over the gzip container -- so changing this level leaves
# every recorded digest in every manifest exactly as it was.
RAW_GZIP_LEVEL = 6

# Seconds of silence -- no slice recorded, in the record phase or the report
# phase -- after which the run says on stdout that it looks stalled
# (`StallWatch`). 0 turns the watch off.
#
# WHY 900, from measurement and not from taste. The cost this guards against
# is real: a QuickBooks crash ("Unrecoverable Error, Code: 30674 10300",
# seen on a monthly `GeneralLedger` slice) blocks the COM call, and an
# unattended run can then write nothing for hours -- most of the run's time
# outside QuickBooks -- and a second crash was seen holding a dead call for
# 15 minutes with zero CPU movement. The cost of a false alarm is the
# opposite one: a line that cries wolf on a legitimately slow report teaches
# an operator to ignore the line (the refused-versus-skipped argument in
# `unverified_claims()`, one level up). So the threshold has to clear the
# slowest HONEST slice by a wide margin:
#
#   * answered report slices average a few seconds;
#   * the slowest answered family, `GeneralLedger`, averages about 10 s, and
#     a large single month can be several MB and thousands of rows;
#   * whole-range requests over decades are the legitimately slow ones and
#     take minutes, not hours.
#
# 900 s is ~100x the slowest family's mean and comfortably past any honest
# slice, while still turning hours of silence into a warning and catching a
# 15-minute hang. A higher value (1,800) would miss that second hang
# entirely; a lower one (240) is defensible for a watched run and is
# exactly what `--stall-seconds` is for.
DEFAULT_STALL_SECONDS = 900
# The floor a non-zero `--stall-seconds` must clear: ~6x the slowest
# answered family's mean. Below it the line would fire on ordinary work.
MIN_STALL_SECONDS = 60
MAX_STALL_SECONDS = 86400
# The longest the watching thread sleeps between two looks. 30 s puts the
# first line of a hang at ~930 s under the default, i.e. never more than one
# poll after the threshold.
STALL_POLL_SECONDS = 30.0


# ---------------------------------------------------------------------------
# Filters: built from a fixed vocabulary, with every text child escaped
# ---------------------------------------------------------------------------

# qbxml.query_body interpolates its `filters` argument raw, so filter XML is
# never formatted at a call site. Everything goes through filter_element(),
# which only emits elements from this vocabulary and escapes text children —
# a value that came out of QuickBooks cannot corrupt a request.
FILTER_ELEMENTS = frozenset({
    "TxnDateRangeFilter", "FromTxnDate", "ToTxnDate",
    "DeletedDateRangeFilter", "FromDeletedDate", "ToDeletedDate",
    "TxnDelType", "ListDelType",
    # Form1099CategoryAccountMapping's own axis (form1099_slices below), and
    # the two children a Lead gap-variant sends (GAP_VARIANTS below).
    "FormType", "NameRangeFilter", "FromModifiedDate", "ToModifiedDate",
    # The report queries' own children (see the report section below).
    "GeneralSummaryReportType", "AgingReportType", "BudgetSummaryReportType",
    "PayrollSummaryReportType", "PayrollDetailReportType", "JobReportType",
    "ReportPeriod", "FromReportDate", "ToReportDate", "FiscalYear",
    # The required references of the record-derived requests
    # (PARAMETER_SOURCES), the AssignToObject axis of DataExtDef, and the
    # cross-type TransactionQuery's own date and detail-level filters.
    "ListID", "PayeeEntityRef", "ItemInventoryAssemblyRef", "TxnDate",
    "TaxAgencyVendorRef", "AssignToObject", "TransactionDateRangeFilter",
    "TransactionDetailLevelFilter",
    # The posting pass.
    "TransactionPostingStatusFilter",
})
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}\Z")
_YEAR_RE = re.compile(r"^\d{4}\Z")


def filter_element(tag, text=None, children=()):
    """One filter element: <tag>escaped text</tag>, <tag>children</tag> or
    <tag/>. `tag` must be in FILTER_ELEMENTS; `text` is escaped, never
    interpolated."""
    if tag not in FILTER_ELEMENTS:
        raise ValueError("not a filter element: " + str(tag)[:40])
    if text is not None and children:
        raise ValueError("filter element takes text or children, not both")
    if text is not None:
        return "<%s>%s</%s>" % (tag, escape(str(text)), tag)
    if children:
        return "<%s>%s</%s>" % (tag, "".join(children), tag)
    return "<%s/>" % tag


def txn_date_range(from_date, to_date):
    """<TxnDateRangeFilter> for one slice. Dates are checked here and escaped
    by filter_element, so neither path can emit markup."""
    for value in (from_date, to_date):
        if not _DATE_RE.match(str(value)):
            raise ValueError("date must be YYYY-MM-DD")
    return filter_element("TxnDateRangeFilter", children=(
        filter_element("FromTxnDate", from_date),
        filter_element("ToTxnDate", to_date),
    ))


def deleted_types(tag, values):
    """The repeated <TxnDelType>/<ListDelType> children of a deleted-record
    query. Both requests are invalid without them."""
    if tag not in ("TxnDelType", "ListDelType"):
        raise ValueError("not a deletion type element")
    return "".join(filter_element(tag, value) for value in values)


# ---------------------------------------------------------------------------
# Form1099CategoryAccountMapping: one slice per form type
# ---------------------------------------------------------------------------
#
# Group Form1099CategoryAccountMappingQuery is `FormType?` then
# `MappingCategory*` (18.0; the 13.0 group had only MappingCategory*). The
# bare tag is valid -- but the Rs declares
# `<Form1099CategoryAccountMappingRet minOccurs="0"/>`, i.e. AT MOST ONE Ret,
# and that Ret carries at most ONE `FormType` with its own
# `CategoryAccountMapping*`. So an unfiltered request can only describe one
# form type, and on a file that maps accounts for two of them the second one
# is not in the answer at all. That is why it is sliced.
#
# `FormType` has NO enumeration to iterate. Its global declaration is
# `<xsd:element name="FormType" type="STRTYPE"/>` in qbxml180.xsd -- a free
# string -- and Intuit's own doc/qbxmlops180.xml prints it as
# `<FormType>STRTYPE</FormType>  <!-- opt -->` with none of the
# "may have one of the following values" comments it prints for every real
# enumeration two lines below, where `MappingCategory` is documented as
# BOX1, BOX2, BOX3, BOX4, BOX5, BOX6, BOX7, BOX8, BOX9, BOX10, BOX11, BOX15,
# BOX16, BOX13A, BOX14, BOX1A, BOX1B, BOX1D (18 at 18.0, the first 16 at
# 17.0). Searched for a form-type enumeration in qbxmlops180.xsd,
# qbxml180.xsd, qbxmltypes180.xsd, qbxmlso180.xsd, doc/qbxmlops180.xml and
# doc/qbxmlops170.xml: there is none.
#
# So the list cannot be discovered by enumeration, and it is MEASURED. It is a
# product fact that ships with the tool, like the ENUMERATED lists above: the
# two forms QuickBooks Desktop's 1099 setup knows. Measured read-only on a
# QuickBooks Desktop 2024 company file: QuickBooks accepts ANY FormType string
# and echoes it (status 0), so a name cannot be probed into existence; only
# MISC and NEC answered with mappings (matched case-insensitively). The
# unfiltered request answers ONE form type (the Rs allows at most one Ret), so
# without this table a file's NEC mappings would never be extracted. Another
# form type on another QuickBooks version is a new measurement, not a guess:
# add it here.
FORM1099_FORM_TYPES = ("MISC", "NEC")
# A value goes into one slice label and into one element's text. Letters,
# digits, dot and dash only: the value stays inside Printer._PRINT_SLICE_RE
# and Store._safe_part, and nothing a value contains can become markup even
# before filter_element escapes it. The LABEL is narrower than the value --
# see slice_label below -- so the dot and the dash are mapped out of it.
_FORM_TYPE_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,23}\Z")
FORM1099_TYPE = "Form1099CategoryAccountMapping"

# ---------------------------------------------------------------------------
# Slice labels: the manifest's own key rule, checked where a label is made
# ---------------------------------------------------------------------------
#
# A record slice's label becomes a key of `manifest.types.<Type>.slices`, so
# it must be a key `manifest.json` accepts -- `spike._MAP_KEY_RE`: letters,
# digits and underscores, at most 60 characters. NO HYPHEN AND NO DOT, which
# makes it the narrowest of the three patterns a label has to satisfy and the
# one easiest to miss: `_PRINT_SLICE_RE` and `_SAFE_PART_RE` both allow `.`
# and `-`, so a hyphenated label would print fine, be a legal path
# component, and then make `validate_manifest` raise in the middle of the
# run -- after records are already on disk. A shape the dry run never emits
# is a shape nothing else checks.
#
# So the rule is enforced where a label is PRODUCED, the way `report_status()`
# enforces `REPORT_STATUSES` where a status is stored and `_key()` enforces
# the same pattern for a report key: a label is refused whatever it is spelled
# as and whatever table a future commit writes it in, and it is refused BEFORE
# the type's first request instead of after its records are on disk. The suite
# proves the tables are clean (`ManifestTests.
# test_every_slice_label_the_code_can_produce_is_a_manifest_key`), which is
# the half a write-point check cannot do: this path is behind a default-off
# flag, so nothing but a live run would otherwise execute it.
_MAP_KEY_SUB = re.compile(r"[^A-Za-z0-9_]")


class SliceLabelError(ValueError):
    """A slice label the manifest would refuse as a key. A ValueError
    still (callers that caught that keep working), but its own class, so
    `main` can turn exactly this one into the clean `error:` line and exit 2
    every sibling refusal gives, without also swallowing an unrelated
    ValueError whose text could carry something else."""


def slice_label(label):
    """One record slice's label, checked against the manifest's key rule."""
    if not isinstance(label, str) or not spike._MAP_KEY_RE.match(label):
        raise SliceLabelError(
            "not a manifest key, so not a slice label: %s -- a slice label "
            "becomes a key of manifest.types.<Type>.slices, which is %s"
            % (str(label)[:40], spike._MAP_KEY_RE.pattern))
    return label


def checked_slice_plan(plan):
    """A [(label, filter XML)] slice plan with every label checked.

    One call at the planner's own exit, so a return path added inside the
    planner cannot escape the check.
    """
    return [(slice_label(label), filters) for label, filters in plan]


def form1099_slices():
    """[(label, filter XML)] for Form1099CategoryAccountMapping.

    Always the unfiltered request first, so its answer stays comparable, then
    one per measured FormType (MISC and NEC). With FORM1099_FORM_TYPES empty
    this is exactly the one unfiltered slice.

    The label is `formtype_<value with every non-key character mapped to _>`,
    because a hyphenated label is not a manifest key (see above). The VALUE
    keeps its dots and dashes -- a measured form type may well be spelled
    `1099-NEC` and the element text has to be verbatim -- so the mapping
    happens on the way into the label, and a collision it could create (two
    values differing only in a mapped character) is REFUSED rather than
    silently merging two slices under one manifest key.
    """
    slices = [(slice_label("all"), "")]
    for value in FORM1099_FORM_TYPES:
        if not _FORM_TYPE_RE.match(str(value)):
            raise SliceLabelError("bad FormType value")
        label = slice_label("formtype_" + _MAP_KEY_SUB.sub("_", str(value)))
        if any(label == existing for existing, _filters in slices):
            raise SliceLabelError("two FormType values share one slice label")
        slices.append((label, filter_element("FormType", value)))
    return slices


# Every value these two enumerations allow. Both elements are repeatable, so
# one request per family asks for everything and QuickBooks' own 90-day window
# filters.
#
# TXN_DEL_TYPES is the 25 values qbXML 13.0 allows, and 13.0 is
# FALLBACK_QBXML, so it is safe at the one version the extractor can drop to.
# It is NOT safe at every version: across every qbxml<ver>.xsd the SDK
# ships, the 25 are all defined from 10.0 up and incomplete below it --
# TransferInventory is missing at 6.0-9.0, VehicleMileage from 5.0 down, and
# more further back (ListDelType's 38 behave the same way: InventorySite is
# missing at 9.0).
# Nothing reachable sends them there -- the extractor speaks the negotiated
# version or FALLBACK_QBXML -- but `--qbxml 8.0` would, so the limit is
# recorded rather than implied to be absent.
# The three payroll values below are added only at a version measured to
# define all 28 -- see txn_del_types().
TXN_DEL_TYPES = (
    "ARRefundCreditCard", "Bill", "BillPaymentCheck", "BillPaymentCreditCard",
    "BuildAssembly", "Charge", "Check", "CreditCardCharge",
    "CreditCardCredit", "CreditMemo", "Deposit", "Estimate",
    "InventoryAdjustment", "Invoice", "ItemReceipt", "JournalEntry",
    "PurchaseOrder", "ReceivePayment", "SalesOrder", "SalesReceipt",
    "SalesTaxPaymentCheck", "TimeTracking", "TransferInventory",
    "VehicleMileage", "VendorCredit",
)
LIST_DEL_TYPES = (
    "Account", "BillingRate", "Class", "Currency", "Customer", "CustomerMsg",
    "CustomerType", "DateDrivenTerms", "Employee", "InventorySite",
    "ItemDiscount", "ItemFixedAsset", "ItemGroup", "ItemInventory",
    "ItemInventoryAssembly", "ItemNonInventory", "ItemOtherCharge",
    "ItemPayment", "ItemSalesTax", "ItemSalesTaxGroup", "ItemService",
    "ItemSubtotal", "JobType", "OtherName", "PaymentMethod",
    "PayrollItemNonWage", "PayrollItemWage", "PriceLevel", "SalesRep",
    "SalesTaxCode", "ShipMethod", "StandardTerms", "ToDo",
    "UnitOfMeasureSet", "Vehicle", "Vendor", "VendorType", "WorkersCompCode",
)
# The three payroll transaction types TxnDelType has on top of the 13.0 set.
# Without them the deletion log is blind to deletions of three of the five
# payroll transactions the extractor reads -- and the deletion log has
# QuickBooks' own 90-day window, so what is missed there can never be
# recovered.
TXN_DEL_TYPES_PAYROLL = (
    "PayrollLiabilityAdjustment", "PayrollPriorPayment",
    "PayrollYearToDateAdjustment",
)
# Which qbXML versions get all 28 values. An explicit measured set and NOT a
# ">= 15.0" rule, because the enumeration is not monotone in the version.
# Measured in every qbxml<ver>.xsd the SDK 18.0 ships:
#   6.0, 7.0, 8.0       24 values, the three absent
#   9.0                 27 values, the three present
#   10.0, 11.0, 12.0    28 values, the three present
#   13.0, 14.0          25 values, the three ABSENT   <- the non-monotone step
#   15.0 - 18.0         28 values, the three present
#
# 9.0 is deliberately NOT in the set although it does define the three.
# The gate's promise is that every one of the 28 is defined at the
# version it sends them to, and 9.0's 27 values do not include
# TransferInventory, which is one of the base 25 -- so sending all 28 there
# would be exactly the rejected request this gate exists to avoid. Every
# remaining member was checked the same way and its TxnDelType is a superset
# of the 28; the test pins that for each one.
#
# A version outside this set gets the 25 instead: sending a value the schema
# does not define makes QuickBooks reject the whole request, and the whole
# deletion log (63 types) is worth more than three types' deletions.
# Re-measure this when a newer SDK lands -- the same step as regenerating
# data/qbxml-queryrq.txt.
TXN_DEL_PAYROLL_VERSIONS = frozenset({
    "10.0", "11.0", "12.0", "15.0", "16.0", "17.0", "18.0",
})


def txn_del_types(version):
    """The TxnDelType values to ask for at one qbXML version."""
    if str(version) in TXN_DEL_PAYROLL_VERSIONS:
        return tuple(sorted(TXN_DEL_TYPES + TXN_DEL_TYPES_PAYROLL))
    return TXN_DEL_TYPES


# ---------------------------------------------------------------------------
# The targets: one row per request family, built from qbxml.py's registry
# ---------------------------------------------------------------------------

# Capabilities per request type, read out of Intuit's qbxml130.xsd /
# qbxmlops130.xsd, NOT guessed: a child the request group does
# not declare makes QuickBooks reject the whole request, which would lose
# that type's records silently.
#
#   iterator      the request type declares the iterator attribute at all.
#                 Only Customer, Vendor and the Item* list queries do; the
#                 other list queries have no iterator (the spike agrees:
#                 Account, Employee, OtherName, Class, StandardTerms,
#                 DateDrivenTerms, SalesTaxCode, PriceLevel, ShipMethod,
#                 PaymentMethod, CustomerType, VendorType, JobType, SalesRep,
#                 CustomerMsg, PayrollItemWage, ToDo, Template and
#                 BillingRate all fell back to a plain query there).
#   active_all    ActiveStatus is in the query group (all list queries but
#                 Template and BillingRate).
#   owner_id      OwnerID is in the query group. Only the types that can
#                 carry custom fields: Account, Customer, Vendor, Employee,
#                 OtherName, Item*, and most transactions. Sending OwnerID 0
#                 to Class, ShipMethod, ToDo, Template, ... is a rejected
#                 request, so OwnerID 0 is sent only where the schema allows
#                 it.
#
# (iterator, active_all, owner_id)
#
# More types, with the group each flag was read out of:
#   ItemSites        ItemSitesQuery = choice(ListID* | ItemSitesFilter)?,
#                    MaxReturned?, ActiveStatus?, IncludeRetElement*; the
#                    request declares the iterator. No OwnerID. query_body
#                    emits MaxReturned before ActiveStatus, which is this
#                    group's order too.
#   Vehicle          ListQuery -> ListFilter (MaxReturned?, ActiveStatus?,
#                    modified dates, name filters). No iterator attribute, no
#                    OwnerID.
#   WorkersCompCode  WorkersCompCodeQuery -> WorkersCompCodeFilter, same as
#                    ListFilter plus From/ToEffectiveDate. No iterator, no
#                    OwnerID.
#   Lead             LeadListQuery -> LeadListFilter -> LeadFilter
#                    (MaxReturned?, modified dates, name filters). The
#                    request declares the iterator, so it is paged; there is
#                    no ActiveStatus and no OwnerID, which is why it is in
#                    qbxml.LIST_TYPES_WITHOUT_ACTIVE.
LIST_CAPABILITIES = {
    "Account": (False, True, True),
    "Customer": (True, True, True),
    "Vendor": (True, True, True),
    "Employee": (False, True, True),
    "OtherName": (False, True, True),
    "Item": (True, True, True),
    "ItemInventory": (True, True, True),
    "ItemInventoryAssembly": (True, True, True),
    "ItemNonInventory": (True, True, True),
    "ItemService": (True, True, True),
    "ItemOtherCharge": (True, True, True),
    "ItemFixedAsset": (True, True, True),
    "ItemGroup": (True, True, True),
    "ItemSubtotal": (True, True, True),
    "ItemDiscount": (True, True, True),
    "ItemPayment": (True, True, True),
    "ItemSalesTax": (True, True, True),
    "ItemSalesTaxGroup": (True, True, True),
    "ItemSites": (True, True, False),
    "Class": (False, True, False),
    "StandardTerms": (False, True, False),
    "DateDrivenTerms": (False, True, False),
    "SalesTaxCode": (False, True, False),
    "PriceLevel": (False, True, False),
    "ShipMethod": (False, True, False),
    "PaymentMethod": (False, True, False),
    "CustomerType": (False, True, False),
    "VendorType": (False, True, False),
    "JobType": (False, True, False),
    "SalesRep": (False, True, False),
    "CustomerMsg": (False, True, False),
    "Currency": (False, True, False),
    "UnitOfMeasureSet": (False, True, False),
    "InventorySite": (False, True, False),
    "PayrollItemWage": (False, True, False),
    "PayrollItemNonWage": (False, True, False),
    # PayrollItem is an 18.0 request (qbxmlops180.xsd) and it is NOT the
    # union of the two above, which is what the name suggests and what
    # Entity/Terms are (both sent too). In the Rs types:
    #   PayrollItemWageQueryRs     PayrollItemWageRet*
    #   PayrollItemNonWageQueryRs  PayrollItemNonWageRet*
    #   PayrollItemQueryRs         choice(PayrollItemWageRet |
    #       PayrollItemAdditionRet | PayrollItemDeductionRet |
    #       PayrollItemCompanyContributionRet |
    #       PayrollItemWorkersCompensationRet |
    #       PayrollItemDirectDepositRet | PayrollItemTaxRet)*
    # The wage half duplicates PayrollItemWage exactly. The non-wage half
    # does not duplicate anything: PayrollItemNonWageRet carries ListCore +
    # Name, IsActive, NonWageType, ExpenseAccountRef, LiabilityAccountRef
    # (5 fields), while the six specific Rets carry 8 to 22 fields each,
    # including Rate, RatePercent, Limit, LimitTimePeriod, CalculatedBasedOn,
    # NetOrGross, Taxability, VendorRef, VendorAccountNumber,
    # PaymentTemplateRef, W2TrackingTypeValue, LiabilityPaymentSchedule,
    # State, TaxCalculatedBasedOn and RateChange -- every one of which is
    # absent from PayrollItemNonWageRet. So this request is the only route to
    # the rates and limits of a company's deductions, taxes and
    # contributions, and it is sent. ListQuery group, so ActiveStatus yes,
    # OwnerID no, and the request declares no iterator attribute.
    "PayrollItem": (False, True, False),
    "ToDo": (False, True, False),
    "Vehicle": (False, True, False),
    "WorkersCompCode": (False, True, False),
    "Template": (False, False, False),
    "BillingRate": (False, False, False),
    "Lead": (True, False, False),
    # Group ListQuery for both (qbxmlops180.xsd): ActiveStatus through
    # ListFilter, no OwnerID; EntityQueryRq declares the iterator and
    # TermsQueryRq does not.
    "Entity": (True, True, False),
    "Terms": (False, True, False),
}

# (owner_id, include_line_items, include_linked_txns) per transaction query;
# every one of them declares the iterator, MaxReturned and
# TxnDateRangeFilter. IncludeLinkedTxns exists on ten of them only, and
# VehicleMileage, Transfer and TimeTracking have neither OwnerID nor
# IncludeLineItems.
#
# BuildAssembly's False in the middle column is the schema's own word and NOT
# the whole story: group BuildAssemblyQuery declares no IncludeLineItems at
# all, because its lines are ComponentItemLineRet and the child that asks for
# them is IncludeComponentLineItems (qbxml180.xsd).
# That child is not in this table because exactly one type carries it: see
# qbxml.COMPONENT_LINE_ITEM_TYPES and _txn_targets() below. Without it every
# BuildAssembly header comes back without its components, so it is sent.
TXN_CAPABILITIES = {
    "VehicleMileage": (False, False, False),
    "Invoice": (True, True, True),
    "SalesReceipt": (True, True, False),
    "CreditMemo": (True, True, True),
    "ReceivePayment": (True, True, False),
    "Estimate": (True, True, True),
    "SalesOrder": (True, True, True),
    "Charge": (True, False, True),
    "Bill": (True, True, True),
    "VendorCredit": (True, True, True),
    "BillPaymentCheck": (True, True, False),
    "BillPaymentCreditCard": (True, True, False),
    "Check": (True, True, True),
    "CreditCardCharge": (True, True, False),
    "CreditCardCredit": (True, True, False),
    "Deposit": (True, True, False),
    "Transfer": (False, False, False),
    "JournalEntry": (True, True, False),
    "ItemReceipt": (True, True, True),
    "PurchaseOrder": (True, True, True),
    "InventoryAdjustment": (True, True, False),
    "BuildAssembly": (True, False, False),
    "SalesTaxPaymentCheck": (True, True, False),
    "TimeTracking": (False, False, False),
    "ARRefundCreditCard": (True, True, False),
    "TransferInventory": (False, True, False),
}

# The payroll transaction family. Group PayrollTxnQuery (qbxml180.xsd) gives
# every one of the five the same three capabilities, so there is no per-type
# table to read: IncludeLineItems yes (each Ret carries a *LineRet), OwnerID
# no, IncludeLinkedTxns no, and no iterator attribute on the request, so they
# are plain queries that cannot be paged. See qbxml.PAYROLL_TXN_TYPES.
#
# PaycheckQueryRq is an 18.0 request that 13.0 does not define. A refusal of
# PayrollItemNonWage (3262) or PayrollLastPeriod (3231) says nothing about
# paychecks, which are transactions stored in the company file, so "payroll
# cannot be extracted" cannot be concluded from them.
#
# Which date the payroll family slices on. PayrollTxnFilter offers a third
# date filter the other transaction families do not have:
#   choice(ModifiedDateRangeFilter | TxnDateRangeFilter |
#          PayrollDateRangeFilter)?
# with PayrollDateRangeFilter = choice(FromPayrollDate?, ToPayrollDate? |
# DateMacro). We send TxnDateRangeFilter, the same filter every other sliced
# type uses, for three reasons and not merely for symmetry:
#   * The slice labels ARE the extraction's period. report_period() reads the
#     year labels back out of the manifest and uses them as the reports'
#     ReportPeriod, and reconcile() compares per-type counts against the
#     spike, whose min_date/max_date are TxnDate. A second date semantics
#     inside one slice plan would make a year label mean two things.
#   * Completeness. The schema makes both dates minOccurs="0" on all five
#     Rets, so neither is guaranteed by the schema, but TxnDate is the field
#     every transaction in QuickBooks has and the one the other 26 types are
#     sliced on; a record whose PayrollDate were empty would be dropped by a
#     PayrollDate window without a trace, which is the silent loss this
#     design exists to prevent.
#   * An import posts on the accounting date, which is TxnDate.
# PayrollDate is not lost by this: it is a field of all five Rets and is
# extracted with the record (IncludeRetElement is never sent).

# The families whose plan is sliced by transaction year. Both of them filter
# with TxnDateRangeFilter: it is in TxnFilter for the transaction family and
# in PayrollTxnFilter for the payroll one.
SLICED_FAMILIES = ("transaction", "payroll_transaction")

# `subscriber_id`  the request's one child is SubscriberID 0 (group
#                  SubscriptionQuery).
# `params`         the request's required references come from records this
#                  run already extracted: a key of PARAMETER_SOURCES, which
#                  builds one slice per record.
# `date_filter`    a sliced environment request: the cross-type
#                  TransactionQuery, whose date filter is
#                  TransactionDateRangeFilter rather than TxnDateRangeFilter.
# `query`          the request this target sends, when it is not the
#                  target's own name: two targets may ask one query in two
#                  shapes and store them apart (the posting pass is a
#                  second TransactionQuery). None = the name.
Target = collections.namedtuple(
    "Target",
    "name family iterator active_all done_status owner_id line_items "
    "component_line_items linked_txns list_meta_data page_size filters "
    "subscriber_id params date_filter query")


def _target(name, family, **kwargs):
    fields = dict(iterator=False, active_all=False, done_status=False,
                  owner_id=False, line_items=False,
                  component_line_items=False, linked_txns=False,
                  list_meta_data=False, page_size=None, filters="",
                  subscriber_id=False, params=None, date_filter=None,
                  query=None)
    fields.update(kwargs)
    return Target(name=name, family=family, **fields)


def query_name(target):
    """The request name a target sends (`<name>QueryRq`)."""
    return target.query or target.name


def _list_targets():
    targets = []
    for name in LIST_TYPES + LIST_TYPES_WITHOUT_ACTIVE:
        if name == "Template":  # queried once, in the environment family
            continue
        iterator, active_all, owner_id = LIST_CAPABILITIES[name]
        targets.append(_target(
            name, "list", iterator=iterator, active_all=active_all,
            # ToDo is the one list query whose group declares DoneStatus, and
            # its documented default is NotDoneOnly -- so without this every
            # completed to-do is missing and nothing says so. The
            # carrier set lives in qbxml.py, where spike.count_body reads it
            # too: a baseline that stayed narrow would turn the widened
            # extraction into a count mismatch.
            done_status=(name in qbxml.DONE_STATUS_TYPES),
            owner_id=owner_id, page_size=LIST_PAGE_SIZE))
    return targets


def _txn_targets():
    targets = []
    for name in TXN_TYPES:
        owner_id, line_items, linked_txns = TXN_CAPABILITIES[name]
        targets.append(_target(
            name, "transaction", iterator=True, owner_id=owner_id,
            line_items=line_items,
            # BuildAssembly is the one transaction query with no
            # IncludeLineItems: its lines are ComponentItemLineRet and
            # IncludeComponentLineItems is what asks for them.
            component_line_items=(name in qbxml.COMPONENT_LINE_ITEM_TYPES),
            linked_txns=linked_txns,
            page_size=TXN_PAGE_SIZE))
    return targets


def _payroll_txn_targets():
    """The five payroll transactions. One shape for all of them (see the
    PayrollTxnQuery notes above): line items yes, no OwnerID, no
    IncludeLinkedTxns, no iterator and therefore no page size."""
    return [
        _target(name, "payroll_transaction", line_items=True)
        for name in PAYROLL_TXN_TYPES
    ]


def _env_targets():
    # One plain request each. Shapes verified in the schema: Preferences and
    # Template take IncludeRetElement only; DataExtDef takes OwnerID (0 = the
    # public custom-field definitions); the two deleted-record queries need
    # their type element spelled out.
    #
    # The whole-file singletons after them have their groups listed in
    # qbxml.META_TYPES' comment: every child is either absent or optional, so
    # each request is the bare tag. Some of them are expected to be refused on
    # a company file without the feature and are in KNOWN_GAPS; the request
    # is sent anyway, because another file may have the feature on and
    # silence would hide it.
    return [
        # IncludeListMetaData is group HostQuery's only other child, and it
        # is a wrapper whose one required child is IncludeMaxCapacity. It is
        # what makes HostRet carry its optional ListMetaData block: the
        # MaxCapacity of 19 lists (Account, BillingRate, Class, CustomerMsg,
        # CustomerType, Entity, Item, JobType, PaymentMethod, PayrollItem,
        # PriceLevel, SalesRep, SalesTaxCode, ShipMethod, Template, Terms,
        # ToDo, Vehicle, VendorType). Without it those fields are absent
        # from the response, which is the under-claim direction no validator
        # can see.
        _target("Host", "environment", list_meta_data=True),
        # DataExtDef comes straight after Host, ahead of every request that
        # carries OwnerID: its records name the owners the rest of the
        # run asks for (`dataext_owners`), so it must be on disk before the
        # first of them goes out -- Company included. DataExtDef takes
        # OwnerID (0 = the public custom-field definitions) on its `all`
        # slice and the AssignToObject branch of the same choice on its
        # `assigned` slice (SLICE_VARIANTS), which is not restricted to an
        # owner and is how a private owner's definitions can reach the
        # records at all.
        _target("DataExtDef", "environment", owner_id=True),
        # OwnerID asks for the company record's own custom fields. Group
        # CompanyQuery is IncludeRetElement* then <OwnerID minOccurs="0"
        # maxOccurs="unbounded"/> -- identical in qbxml130.xsd and
        # qbxml180.xsd. Sent as the bare tag, company-level data
        # extensions would never be requested, which the XSD gate cannot
        # see -- see the note at dry_run_requests.
        _target("Company", "environment", owner_id=True),
        _target("Preferences", "environment"),
        _target("Template", "environment"),
        _target("TxnDeleted", "environment",
                filters=deleted_types("TxnDelType", TXN_DEL_TYPES)),
        _target("ListDeleted", "environment",
                filters=deleted_types("ListDelType", LIST_DEL_TYPES)),
        _target("AccountTaxLineInfo", "environment"),
        _target("SalesTaxPayable", "environment"),
        _target("SalesTaxReturn", "environment"),
        _target("Form1099CategoryAccountMapping", "environment"),
        _target("CompanyActivity", "environment"),
        _target("BarCode", "environment"),
        _target("PayrollLastPeriod", "environment"),
        # Two 18.0 singletons (qbxml180.xsd).
        # EmployeeDefault: group EmployeeDefaultQuery is IncludeRetElement*
        # only, so the bare tag, and its Rs carries one optional
        # EmployeeDefaultRet -- the payroll defaults new employees inherit.
        _target("EmployeeDefault", "environment"),
        # Alert: group AlertQuery is <OwnerID maxOccurs="unbounded"/> with the
        # default minOccurs of 1, so OwnerID is the request's only child AND
        # required -- the one type where OwnerID is not the optional
        # custom-field selector it is everywhere else (see
        # qbxml._ARGUMENT_EXTRA_TYPES). "0" is the public owner, and it is the
        # only value we can send: OwnerID is GUIDTYPE, whose pattern is
        # `0|{GUID}`, and an integrated application's own alerts sit under
        # that application's GUID, which is not ours to invent.
        _target("Alert", "environment", owner_id=True),
        # ReceivePaymentToDeposit: group IncludeRetElement* only, so the bare
        # tag. Its Ret carries TxnLineID beside TxnID, which no other
        # per-type query returns.
        _target("ReceivePaymentToDeposit", "environment"),
        # The SubscriptionQuery requests, SubscriberID 0. This one is a
        # member of QBXMLMsgsRq; the other three are members of
        # QBXMLSubscriptionMsgsRq, go out through ProcessSubscription and
        # run after every record (`_subscription_targets`).
        _target("DataEventRecoveryInfo", "environment", subscriber_id=True),
        # The cross-type TransactionQuery, asked for its LINE rows as data.
        # Group TransactionFilter declares
        # TransactionDetailLevelFilter with default="SummaryOnly" and the
        # enumeration All | SummaryOnly | AllExceptSummary (qbxml180.xsd;
        # Intuit's doc/qbxmlops180.xml prints `SummaryOnly [DEFAULT]`). `All`
        # is the value that returns the line rows -- every TransactionRet
        # with its TxnLineID -- together with the summary rows, i.e. the
        # widest answer the request has. The request declares the iterator,
        # and TransactionFilter's MaxReturned precedes the date filter, which
        # is the order query_body emits. Sliced by year on
        # TransactionDateRangeFilter, plus an open-ended slice before the
        # first year and after the last (Extractor._plan), so the slices
        # partition every date there is.
        _target("Transaction", "environment", iterator=True,
                page_size=LIST_PAGE_SIZE,
                filters=filter_element("TransactionDetailLevelFilter",
                                       TRANSACTION_DETAIL_LEVEL),
                date_filter="TransactionDateRangeFilter"),
        # The posting pass: QuickBooks' OWN answer to "which
        # transactions post". TransactionFilter declares
        # TransactionPostingStatusFilter (Either | NonPosting | Posting,
        # default Either; qbxml180.xsd), after TransactionDetailLevelFilter.
        # One SummaryOnly row per posting transaction, sliced exactly like the
        # Transaction target above (every field of the row, like every other
        # request: no IncludeRetElement is ever sent). The
        # cross-check fails the run on any posting TxnID no Journal slice
        # contains (`journal_posting_txn_absent`) -- the reverse direction of
        # R3, closed by a measurement instead of a hand-written list of
        # posting types.
        _target(POSTING_PASS_TYPE, "environment", query="Transaction",
                iterator=True, page_size=LIST_PAGE_SIZE,
                filters=(filter_element("TransactionDetailLevelFilter",
                                        "SummaryOnly")
                         + filter_element("TransactionPostingStatusFilter",
                                          "Posting")),
                date_filter="TransactionDateRangeFilter"),
    ]


# The posting pass: the type name its rows are stored under
# (json/TransactionPosting.ndjson), apart from the Transaction target's.
POSTING_PASS_TYPE = "TransactionPosting"


# The value of TransactionDetailLevelFilter the extractor sends (see the
# Transaction target above). The spike's own tally keeps the schema default
# (SummaryOnly): it is a per-transaction COUNT, and line rows would inflate it.
TRANSACTION_DETAIL_LEVEL = "All"


def _derived_targets():
    """The requests whose required references come from extracted records.

    They come after every list they read their parameters from (Vendor,
    ItemInventoryAssembly, ItemSalesTax) -- only the three
    ProcessSubscription queries follow them in TARGETS -- so the records are on
    disk -- in this invocation, or in the root a --resume continues -- before
    the first of them is planned. Groups, measured in qbxml180.xsd:
      BillToPay               PayeeEntityRef (required), APAccountRef?,
                              DueDate?, CurrencyFilter?, IncludeRetElement*
      ItemAssembliesCanBuild  ItemInventoryAssemblyRef, TxnDate (both
                              required)
      SalesTaxReturnLine      TaxAgencyVendorRef (required, repeatable)
    None declares an iterator, MaxReturned, ActiveStatus or OwnerID.
    """
    return [_target(name, "environment", params=name)
            for name in PARAMETER_SOURCES]


# name -> (the types its parameters are read from, what one slice asks for).
# A slice is ONE record's reference: a refusal for one record (a vendor
# QuickBooks will not compute a bill-to-pay list for) then costs that record
# only, and is recorded with its code like any other slice.
PARAMETER_SOURCES = {
    "BillToPay": (("Vendor",),
                  "one request per Vendor: PayeeEntityRef = its ListID"),
    "ItemAssembliesCanBuild": (
        ("ItemInventoryAssembly",),
        "one request per ItemInventoryAssembly: its ListID, as of the last "
        "day of the extraction's own period (assembly_build_date)"),
    "SalesTaxReturnLine": (
        ("ItemSalesTax", "Vendor"),
        "one request per tax agency: every distinct ItemSalesTax.TaxVendorRef "
        "and every Vendor with IsSalesTaxAgency or IsTaxAgency true"),
}


def _subscription_targets():
    """The three queries that go out through ProcessSubscription
    (qbxml.SUBSCRIPTION_TYPES), SubscriberID 0. LAST in TARGETS: the
    method is the least exercised path, and whatever it answers, every
    record is on disk before it is asked."""
    return [_target(name, "environment", subscriber_id=True)
            for name in ("DataEventSubscription", "UIEventSubscription",
                         "UIExtensionSubscription")]


TARGETS = tuple(_env_targets() + _list_targets() + _txn_targets()
                + _payroll_txn_targets() + _derived_targets()
                + _subscription_targets())
TARGETS_BY_NAME = {target.name: target for target in TARGETS}


def target_filters(target, version):
    """A target's filter XML at one qbXML version.

    Only `TxnDeleted` differs by version, and it is named here rather than
    carried in the Target, so that `target.filters` stays the version-safe
    value every other code path can use without knowing a version. The
    upgrade is the explicit step, the safe set the default.
    """
    if target.name == "TxnDeleted":
        return deleted_types("TxnDelType", txn_del_types(version))
    return target.filters


def request_body(target, *, iterator=None, iterator_id=None, filters=None,
                 use_iterator=None, owners=None):
    """One request for a target, through qbxml.query_body.

    IncludeRetElement is never sent: omitting it is what makes QuickBooks
    return every field. MaxReturned goes only into an iterator request.

    `owners` is the OwnerID set of a target that carries one: every owner
    the extracted DataExtDef records name (`Extractor.owner_ids`), `0`
    first. Without it a request carries the public owner `0` alone, which is
    all a request can carry before DataExtDef has been read.
    """
    paging = target.iterator if use_iterator is None else use_iterator
    return query_body(
        query_name(target),
        iterator=iterator,
        iterator_id=iterator_id,
        max_returned=target.page_size if (paging and iterator) else None,
        active_all=target.active_all,
        filters=target.filters if filters is None else filters,
        done_status="All" if target.done_status else None,
        include_list_meta_data=target.list_meta_data,
        include_line_items=target.line_items,
        include_component_line_items=target.component_line_items,
        include_linked_txns=target.linked_txns,
        owner_id=(tuple(owners or PUBLIC_OWNERS) if target.owner_id
                  else None),
        subscriber_id="0" if target.subscriber_id else None,
    )


# The owner a request asks for when no DataExtDef record names another: `0`,
# the public custom-field set.
PUBLIC_OWNERS = ("0",)


# ---------------------------------------------------------------------------
# Report queries: QuickBooks' own summary figures
# ---------------------------------------------------------------------------
#
# The second, independent check on the extraction (reconcile() below is the
# first), and the figures an import of the extract can be verified against.
#
# Shapes read out of Intuit's qbxml130.xsd (groups GeneralSummaryReportQuery,
# AgingReportQuery, ReportCoreFilter, SelectionCriteriaSummary) and
# qbxmlops130.xsd (GeneralSummaryReportQueryRqType, AgingReportQueryRqType,
# both a single group reference; the Rs types carry one ReportRet). The child
# sequence is a contract, exactly like the list and transaction queries':
#
#   GeneralSummaryReportQueryRq: GeneralSummaryReportType, DisplayReport?,
#     ReportCoreFilter (choice(ReportPeriod | ReportDateMacro)?,
#     ReportAccountFilter?, ReportEntityFilter?, ReportItemFilter?,
#     ReportClassFilter?, ReportTxnTypeFilter?,
#     choice(ReportModifiedDateRangeFilter | ReportModifiedDateRangeMacro)?,
#     ReportDetailLevelFilter?, ReportPostingStatusFilter?),
#     SummarizeColumnsBy?, IncludeSubcolumns?, SelectionCriteriaSummary
#     (ReportCalendar?, ReturnRows?, ReturnColumns?), ReportBasis?
#   AgingReportQueryRq: AgingReportType, DisplayReport?, ReportCoreFilter,
#     IncludeColumn*, IncludeAccounts?, ReportAgingAsOf?
#   PayrollSummaryReportQueryRq: PayrollSummaryReportType, DisplayReport?,
#     PayrollReportCoreFilter (ReportCoreFilter without ReportTxnTypeFilter),
#     SummarizeColumnsBy?, IncludeSubcolumns?, SelectionCriteriaSummary
#   PayrollDetailReportQueryRq: PayrollDetailReportType, DisplayReport?,
#     PayrollReportCoreFilter, SummarizeRowsBy?, IncludeColumn*,
#     IncludeAccounts?, ReportOpenBalanceAsOf?
#   JobReportQueryRq: JobReportType, DisplayReport?, ReportCoreFilter,
#     SummarizeColumnsBy?, IncludeSubcolumns?
#   BudgetSummaryReportQueryRq: BudgetSummaryReportType, DisplayReport?,
#     FiscalYear, BudgetCriterion?, choice(ReportPeriod | ReportDateMacro)?,
#     ReportClassFilter?, SummarizeBudgetColumnsBy?, SummarizeBudgetRowsBy?
#
# We send the type and ReportPeriod and nothing else: every other child is
# optional, and QuickBooks' own default for each is what the extract wants
# to be checked against. The one exception is the budget report, whose
# FiscalYear is NOT optional (minOccurs defaults to 1): it gets the type and
# FiscalYear, and no ReportPeriod, because the fiscal year already names the
# span and a second window could only contradict it.
#
# DisplayReport is NEVER sent. It opens the report in the QuickBooks UI, and a
# QuickBooks window on screen makes the next SDK call fail with 0x80040414
# ("A modal dialog box is showing"). The extraction is unattended, so nothing
# may put a window on screen.

# The six enumerations, complete, as the schema declares them. A report whose
# type value is not in its own request's enumeration is a coding error, not a
# QuickBooks error: it would be rejected with the whole request.
GENERAL_SUMMARY_REPORT_TYPES = frozenset({
    "BalanceSheetByClass", "BalanceSheetPrevYearComp", "BalanceSheetStandard",
    "BalanceSheetSummary", "CustomerBalanceSummary", "ExpenseByVendorSummary",
    "IncomeByCustomerSummary", "InventoryStockStatusByItem",
    "InventoryStockStatusByVendor", "IncomeTaxSummary",
    "InventoryValuationSummary", "InventoryValuationSummaryBySite",
    "LotNumberInStockBySite", "PhysicalInventoryWorksheet",
    "ProfitAndLossByClass", "ProfitAndLossByJob",
    "ProfitAndLossPrevYearComp", "ProfitAndLossStandard",
    "ProfitAndLossYTDComp", "PurchaseByItemSummary",
    "PurchaseByVendorSummary", "SalesByCustomerSummary", "SalesByItemSummary",
    "SalesByRepSummary", "SalesTaxLiability", "SalesTaxRevenueSummary",
    "SerialNumberInStockBySite", "TrialBalance", "VendorBalanceSummary",
})
AGING_REPORT_TYPES = frozenset({
    "APAgingDetail", "APAgingSummary", "ARAgingDetail", "ARAgingSummary",
    "CollectionsReport",
})
BUDGET_SUMMARY_REPORT_TYPES = frozenset({
    "BalanceSheetBudgetOverview", "BalanceSheetBudgetVsActual",
    "ProfitAndLossBudgetOverview", "ProfitAndLossBudgetPerformance",
    "ProfitAndLossBudgetVsActual",
})
PAYROLL_SUMMARY_REPORT_TYPES = frozenset({
    "EmployeeEarningsSummary", "PayrollLiabilityBalances", "PayrollSummary",
})
PAYROLL_DETAIL_REPORT_TYPES = frozenset({
    "EmployeeStateTaxesDetail", "PayrollItemDetail", "PayrollReviewDetail",
    "PayrollTransactionDetail", "PayrollTransactionsByPayee",
})
# JobReportType's enumeration also contains the empty string, which is a
# quirk of the schema file and not a report; an empty type element is left
# out, because QuickBooks has nothing to answer for it.
JOB_REPORT_TYPES = frozenset({
    "ItemEstimatesVsActuals", "ItemProfitability",
    "JobEstimatesVsActualsDetail", "JobEstimatesVsActualsSummary",
    "JobProfitabilityDetail", "JobProfitabilitySummary",
})
REPORT_TYPE_ELEMENT = {
    "GeneralSummaryReport": "GeneralSummaryReportType",
    "AgingReport": "AgingReportType",
    "BudgetSummaryReport": "BudgetSummaryReportType",
    "PayrollSummaryReport": "PayrollSummaryReportType",
    "PayrollDetailReport": "PayrollDetailReportType",
    "JobReport": "JobReportType",
}
REPORT_TYPE_VALUES = {
    "GeneralSummaryReport": GENERAL_SUMMARY_REPORT_TYPES,
    "AgingReport": AGING_REPORT_TYPES,
    "BudgetSummaryReport": BUDGET_SUMMARY_REPORT_TYPES,
    "PayrollSummaryReport": PAYROLL_SUMMARY_REPORT_TYPES,
    "PayrollDetailReport": PAYROLL_DETAIL_REPORT_TYPES,
    "JobReport": JOB_REPORT_TYPES,
}

# `fiscal_year` is None for every report whose period is a date range, and a
# year for the budget report, which takes a FiscalYear instead (see above).
Report = collections.namedtuple("Report", "request type_value fiscal_year",
                                defaults=(None,))


# The reports with a date-range period. Each one is named in the manifest and
# on disk by its type value.
#
# The first six are the figures an import of the extract can be verified
# against. The other four:
#   PayrollSummary, PayrollTransactionDetail  the only route to payroll
#       figures on a file whose payroll *item* queries are subscription-gated
#       (PayrollItemNonWage answers 3262). A refusal is a recorded
#       result and says definitively that payroll cannot be read from
#       this file.
#   JobEstimatesVsActualsSummary, JobProfitabilitySummary  QuickBooks' own
#       per-job roll-up ACROSS transaction types (estimate vs invoice vs bill
#       vs time). A per-type extraction cannot check that linkage against
#       itself, which is the same reason the trial balance is here. The
#       *Detail variants are left out: they are one row per transaction, i.e.
#       exactly the records themselves.
REPORTS = (
    Report("GeneralSummaryReport", "TrialBalance"),
    Report("GeneralSummaryReport", "BalanceSheetStandard"),
    Report("GeneralSummaryReport", "ProfitAndLossStandard"),
    Report("GeneralSummaryReport", "InventoryValuationSummary"),
    Report("AgingReport", "ARAgingSummary"),
    Report("AgingReport", "APAgingSummary"),
    Report("PayrollSummaryReport", "PayrollSummary"),
    Report("PayrollDetailReport", "PayrollTransactionDetail"),
    Report("JobReport", "JobEstimatesVsActualsSummary"),
    Report("JobReport", "JobProfitabilitySummary"),
)

# The budget report is the ONLY way to reach budgets in qbXML: there is no
# budget list query, so without this a company's budgets are simply absent
# from the extract. Its FiscalYear is required and takes one year, so one
# request is sent per year of the extraction's own period, for both budget
# kinds (a company can budget P&L accounts, balance-sheet accounts, or
# both -- asking for only one of them would be a new silent gap). The
# "Overview" types are the budget figures themselves; the VsActual and
# Performance types are the same figures next to actuals we already extract.
#
# FiscalYear is the calendar year a fiscal year starts in, so the calendar
# years of the extraction period cover every fiscal year it touched.
BUDGET_REPORT_TYPES = ("ProfitAndLossBudgetOverview",
                       "BalanceSheetBudgetOverview")


def report_key(report):
    """The name a report is stored and reported under.

    A budget report carries its fiscal year, so the two kinds times every
    year of the period stay separate entries. The separator is "_", because
    the manifest's map keys are [A-Za-z0-9_] (spike._MAP_KEY_RE).
    """
    if report.fiscal_year is None:
        return report.type_value
    return "%s_%04d" % (report.type_value, int(report.fiscal_year))


def budget_reports(from_date, to_date):
    """One budget report per kind per fiscal year of the period, or () when
    there is no period to derive years from."""
    if not (_DATE_RE.match(str(from_date)) and _DATE_RE.match(str(to_date))):
        return ()
    first, last = int(str(from_date)[:4]), int(str(to_date)[:4])
    if last < first:
        return ()
    return tuple(
        Report("BudgetSummaryReport", type_value, year)
        for year in range(first, last + 1)
        for type_value in BUDGET_REPORT_TYPES)


def report_plan(from_date, to_date):
    """Every report request of a full run, in the order it is sent."""
    return REPORTS + budget_reports(from_date, to_date)


def report_body(report, from_date, to_date):
    """One report request, through qbxml.query_body.

    The children go in as `filters`, which is the only raw slot query_body
    has; each of them is built by filter_element, so the dates are escaped
    and the element names come from FILTER_ELEMENTS. The report families are
    "meta" in the registry, which carries none of query_body's optional
    children, so the request is exactly the type element and either
    ReportPeriod or (for the budget report) FiscalYear.
    """
    element = REPORT_TYPE_ELEMENT[report.request]
    if report.type_value not in REPORT_TYPE_VALUES[report.request]:
        raise ValueError("not a %s value" % element)
    children = filter_element(element, report.type_value)
    if report.fiscal_year is not None:
        if not _YEAR_RE.match(str(report.fiscal_year)):
            raise ValueError("fiscal year must be four digits")
        children += filter_element("FiscalYear", str(report.fiscal_year))
        return query_body(report.request, filters=children)
    for value in (from_date, to_date):
        if not _DATE_RE.match(str(value)):
            raise ValueError("date must be YYYY-MM-DD")
    children += filter_element("ReportPeriod", children=(
        filter_element("FromReportDate", from_date),
        filter_element("ToReportDate", to_date),
    ))
    return query_body(report.request, filters=children)




def report_period(manifest, spike_result=None):
    """(from, to) for ReportPeriod: the range the extraction actually covered.

    First choice is the extraction's own slice plan in the manifest (the year
    labels it recorded), so the figures are "as of" the extraction
    boundary. Second choice is the spike's earliest min_date to its latest
    max_date. (None, None) when neither says anything, and then no report is
    sent: a period invented here would make the figures unusable as a check.
    """
    years = []
    for entry in (manifest.get("types") or {}).values():
        if not isinstance(entry, dict):
            continue
        for label in entry.get("planned_slices") or []:
            if isinstance(label, str) and _YEAR_RE.match(label):
                years.append(int(label))
    if years:
        return "%04d-01-01" % min(years), "%04d-12-31" % max(years)
    dates = []
    transactions = (spike_result or {}).get("transactions")
    if isinstance(transactions, dict):
        for entry in transactions.values():
            if not isinstance(entry, dict):
                continue
            for key in ("min_date", "max_date"):
                value = entry.get(key)
                if isinstance(value, str) and _DATE_RE.match(value):
                    dates.append(value)
    if dates:
        return min(dates), max(dates)
    return None, None


def count_rows(element):
    """How many report rows the response carried: DataRow, TextRow,
    SubtotalRow and TotalRow (ReportData's own choice, per the schema). A
    count, never a value — this is what reaches the manifest."""
    if element is None:
        return 0
    return sum(1 for node in element.iter() if node.tag.endswith("Row"))


def _report_int(element, tag):
    """ReportRet's own NumRows/NumColumns, or None when absent or not a
    number. QuickBooks' count, next to ours, so the two can disagree
    visibly."""
    if element is None:
        return None
    return _int_or_none(element.findtext(tag))


def count_col_desc(element):
    """How many `ColDesc` elements the response carried, or None.

    A structural count and nothing else -- a column TITLE is QuickBooks' own
    text and is deliberately never stored. It is here because it is the free
    measurement the checks need: some report types send both a plain and an
    `IncludeSubcolumns` request over the same period, so comparing the two
    responses' column counts answers whether QuickBooks returns the
    subcolumns without the child, which no schema can say
    (`subcolumn_comparison`).
    """
    if element is None:
        return None
    return sum(1 for child in element if child.tag == "ColDesc")


def spike_record_span(spike_result):
    """(earliest, latest) TxnDate the spike measured, or None.

    `plan()` checks the fiscal-year grid against this: a record outside the
    grid is a record no slice ever asks for, and nothing else would notice.
    """
    dates = []
    transactions = (spike_result or {}).get("transactions") \
        if isinstance(spike_result, dict) else None
    if isinstance(transactions, dict):
        for entry in transactions.values():
            if not isinstance(entry, dict):
                continue
            for key in ("min_date", "max_date"):
                value = entry.get(key)
                if isinstance(value, str) and _DATE_RE.match(value):
                    dates.append(value)
    return (min(dates), max(dates)) if dates else None


# The child whose presence names a request's variant for the ColDesc
# comparison. One name, read from the registry's own vocabulary.
_SUBCOLUMN_CHILD = "IncludeSubcolumns"


class ReportCapReached(Exception):
    """The report phase reached --max-requests and stopped.

    Deliberately NOT a QBError: it is our own decision, not QuickBooks'
    answer, and no per-report handler may swallow it.
    """


class ReportPhase:
    """The report phase's bookkeeping: the cap, the sidecar, the aggregates.

    It owns three things the phase cannot be honest without:

      * the **request counter** against `--max-requests`. Every request
        the phase sends goes through `spend()`, retries and probe requests
        included, so the cap counts what was really sent;
      * the **sidecar**, which is the authority on what is done. It is loaded
        at the start (so a resume skips what a previous run recorded) and
        appended to as each slice finishes;
      * the **aggregates**, which are recomputed from the sidecar rather than
        accumulated next to it -- so a manifest that lags by up to
        `REPORT_MANIFEST_EVERY` slices still describes exactly the evidence it
        was derived from.
    """

    def __init__(self, store, max_requests, grid=None,
                 first_month_source=None, progress=None):
        # No `version` here: every request of the phase goes out at
        # `Extractor.version`. One copy of a value two places could disagree
        # about is one too many.
        self.store = store
        self.max_requests = int(max_requests)
        self.grid = grid
        self.first_month_source = first_month_source
        self.progress = progress
        self.sent = 0
        self.cap_reached = False
        self.stopped = None
        self.total = 0
        self.sub_slices = 0
        self.resumed_splits = 0
        # `--retry-refused`: how many recorded refusals this invocation asked
        # again. Counted here and reported, because a run that re-asked
        # nothing and a run that re-asked 420 slices are different runs.
        self.retried = 0
        self.since_manifest = 0
        self.planned = {}
        # The planned slices themselves, for `shape_source`'s per-REQUEST
        # counts. `planned` is the per-type tally and cannot answer "how many
        # requests go out on a shape QuickBooks has already answered".
        self.planned_items = ()
        self.probe = {}
        # The (from, to) months R5's probe could ask over, best first.
        self.probe_periods = ()
        # How the Cash GeneralLedger is sliced (`Extractor._report_plan_
        # phase`): {} until the plan is built.
        self.cash_ledger = {}
        self.fiscal_year = {}
        self.started = time.monotonic()
        # The authority on what is done, and the evidence of it.
        self.slices = store.load_report_sidecar()
        self.resumed = len(self.slices)
        # The lines as an EARLIER invocation left them: the
        # one door for an unsplittable slice whose session died is a later
        # invocation, never the one it died in.
        self.previous = dict(self.slices)
        self.died_reasked = 0
        # Point-in-time slices an earlier version split by period,
        # asked again whole (once) by this invocation.
        self.position_reasked = 0
        # What this root has learned (read back on every invocation, so
        # a resume plans what the killed run had reached), and the slices a
        # previous invocation had in flight when it ended.
        self.learned = LearnedRefusals(store)
        self.in_flight = store.load_in_flight()
        self.in_flight_resumed = 0
        self.learned_reasked = 0
        # Split parents this invocation already walked, so re-walking a
        # type after a lesson does not count a ladder twice.
        self.walked_splits = set()
        # Which response each stored report file holds now
        # (`Store.load_report_file_shapes`), kept current by `record()`, so
        # a re-ask of another shape never overwrites it (`storage_name`).
        # A shape is (IncludeColumn count, date axis).
        self.file_shapes = store.load_report_file_shapes()
        # The types whose probe failed in this invocation with no
        # finished set to fall back on, i.e. that go out in QuickBooks'
        # default layout. A `done` line of theirs answered with a measured
        # set is kept as the answer, never asked again narrower (`recorded`).
        self.fallback_types = set()

    def recorded(self, planned):
        """The sidecar's line for this slice, or None when it has none.

        The comparison is against the slice ABOUT TO BE SENT and not against
        its key alone, because a key does not determine a period: some
        slices (`<Type>_all` and `<Type>_cum_<basis>`) take their
        `ReportPeriod` from the grid's whole SPAN, which their key does not
        mention. Two invocations on one root with different grids -- a fresher
        `--spike`, another `--from-year`/`--to-year` -- would therefore
        collide: the second run would skip the slice, the stored report would
        still cover the first run's narrower period, and `report_plan.grid`
        would claim the wider one.

        The line carries `from`, `to` and `fiscal_year`, so the period a
        recorded slice really covers is comparable, and a key whose period
        moved reads as "not recorded" and is asked again. A line whose period
        agrees is the slice we would send, whatever else it is stored under --
        which also means a key two different slices could ever spell the same
        way can no longer be mistaken for a slice over another period.
        """
        line = self.slices.get(planned.key)
        if line is None:
            return None
        if (line.get("from") != planned.from_date
                or line.get("to") != planned.to_date
                or line.get("fiscal_year") != planned.fiscal_year):
            return None
        # The same period asked on ANOTHER axis is another request. An
        # AuditTrail line written by an older version went out with
        # `ReportPeriod`, which QuickBooks ignores for it (it answers over
        # today, empty), so such a line carries no `date_axis` and is not the
        # request this code sends: the slice is asked again, stored beside the
        # old answer (`storage_name`), and the completeness gates judge the
        # new one.
        if line.get("date_axis") != report_requests.date_axis(planned):
            return None
        # The same holds for the COLUMNS. R5's
        # set can differ between invocations (only when the root
        # holds no finished set measured under this invocation's conditions:
        # `Extractor._recorded_probes`), so a line recorded with
        # another `IncludeColumn` count than this invocation's request
        # carries describes a different request -- the `column_map_broken`
        # errors of a probe that fell back to the full set, the default
        # layout of one that failed, a set a later probe widened or
        # narrowed. It reads as "not recorded" and is asked again with the
        # set this invocation measured, which is what makes
        # `columns_changed_on_resume`'s remedy ("re-ask them with
        # --reports-only") true. A `split` parent is left alone: it holds no
        # data, its children are re-planned (`_resume_split`) and each child
        # is compared here in its own right -- re-asking the parent whole
        # would resend the request that crashed QuickBooks.
        #
        # A DIED line is left alone too: an `error`
        # whose session died with it (`SPLIT_SESSION_DIED`,
        # `SPLIT_IN_FLIGHT`) is the one request that may have taken
        # QuickBooks down, and its door is `_died_reask` -- asked once more,
        # by a later invocation, never again once its line carries
        # `retried`. Were it read as "not recorded" because only the column
        # count moved (a probe that failed in one invocation and measured in
        # the next), it would be sent whole as a fresh slice with no limit,
        # once per invocation whose count differed. The line is returned, so
        # the limit holds; the re-ask it allows goes out with this
        # invocation's set.
        columns = line.get("columns")
        if (line.get("status") != _SPLIT_STATUS
                and not _died_line(line)
                and isinstance(columns, int) and not isinstance(columns, bool)
                and columns != len(planned.columns)):
            # A type whose probe failed in
            # this invocation goes out in the default layout only for want
            # of a measured set; a slice an earlier invocation ANSWERED with
            # a measured set is not asked again narrower -- that answer
            # stands (the type is still `failed`, and loud).
            if (planned.report_type in self.fallback_types
                    and not planned.columns and columns > 0
                    and line.get("status") == "done"):
                return line
            return None
        return line

    def storage_name(self, planned):
        """The name this slice's response is stored under.

        `planned.key` -- `reports/<key>.json` -- unless that file already
        holds a response of ANOTHER shape (another `IncludeColumn` count, or
        another date axis: an AuditTrail month asked with `ReportPeriod`
        by an older version and with the modified-date filter by this one),
        which is then left as it is and the new response goes to
        `<key>.c<count>` (`SHAPE_NAME_FORMAT`; `<key>.c<count>m` for the
        modified-date axis, `MODIFIED_SHAPE_NAME_FORMAT`). A re-ask of the
        same shape replaces its own file. Decided from the sidecar alone, so a
        kill between a write and its line leaves the next try writing the same
        name."""
        shape = report_shape(len(planned.columns),
                             report_requests.date_axis(planned))
        canonical = "reports/%s.json" % planned.key
        held = self.file_shapes.get(canonical)
        if held is None or held == shape:
            return planned.key
        return shape_name(planned.key, *shape)

    def spend(self, count=1):
        """Count requests against the cap, and stop the phase on reaching it.

        It raises BEFORE the request goes out, so `sent` is what was really
        sent and the cap is a cap rather than a cap plus one.
        """
        if self.sent + int(count) > self.max_requests:
            self.cap_reached = True
            raise ReportCapReached(
                "the report phase reached --max-requests (%d)"
                % self.max_requests)
        self.sent += int(count)

    def record(self, entry):
        """One finished slice: appended to the sidecar, then counted."""
        self.store.append_report_slice(entry)
        self.slices[entry["key"]] = sanitized_report_slice(entry)
        stored = (entry.get("json") or {}).get("file")
        columns = entry.get("columns")
        if (isinstance(stored, str) and isinstance(columns, int)
                and not isinstance(columns, bool)):
            self.file_shapes[stored] = report_shape(
                columns, entry.get("date_axis"))
        self.since_manifest += 1
        return entry

    # -- the crash marker -----------------------------------------------
    def take_in_flight(self, planned):
        """True (once) when QuickBooks' crash dialog was seen while THIS
        slice's request was out in an earlier invocation, and the slice has
        no line yet. The marker is rewritten without it, so it is re-asked
        smaller exactly once."""
        entry = in_flight_of(planned)
        if entry not in self.in_flight:
            return False
        self.in_flight = [item for item in self.in_flight if item != entry]
        self.store.write_in_flight(self.in_flight)
        self.in_flight_resumed += 1
        return True

    def aggregates(self):
        return report_aggregates(list(self.slices.values()), self.planned,
                                 self.probe, self.learned)

    def section(self, aggregates=None):
        """The manifest's `report_plan` block: the phase, in numbers.

        `aggregates` is passed in when the caller has just computed it, so
        one manifest write costs one pass over the sidecar rather than two.
        """
        if aggregates is None:
            aggregates = self.aggregates()
        grid = self.grid
        probe_types = report_requests.column_probe_types()
        return {
            "planned": self.total,
            "sent": self.sent,
            "max_requests": self.max_requests,
            "cap_reached": self.cap_reached,
            "manifest_every": REPORT_MANIFEST_EVERY,
            "resumed": self.resumed,
            "sub_slices": self.sub_slices,
            # How many split parents this invocation re-planned the ladder of.
            # It is also the one reader of a recorded line's
            # `split_into`: a parent is only trusted while the ladder this
            # code builds is the ladder the line says was built.
            "resumed_splits": self.resumed_splits,
            # `--retry-refused`, and the measurement the plan now rests on.
            "retried": self.retried,
            # Every refusal this root LEARNED, with its evidence -- the
            # code QuickBooks answered and the key of the slice (or probe)
            # that taught it -- so `gen_child_validity.py` can fold it into
            # the measured table and a reader can see why a child is gone.
            "learned": self.learned.section(),
            # Refused slices asked again because a lesson changed their
            # request, and slices a previous invocation left in flight that
            # this one re-asked smaller instead of identically.
            "learned_reasked": self.learned_reasked,
            # Unsplittable slices whose session died in an earlier
            # invocation, asked again once by this one.
            "died_reasked": self.died_reasked,
            # `split` parents of a POSITION (from an older root) asked
            # again whole by this invocation; their period children are
            # counted per type as `superseded_sub_slices`, never as data.
            "position_reasked": self.position_reasked,
            "in_flight_resumed": self.in_flight_resumed,
            "child_validity": dict(
                reports.child_validity_coverage(),
                # `manifest.json`'s map keys are `[A-Za-z0-9_]{1,60}`, and
                # the table's header facts are hyphenated, so they are
                # re-spelled here rather than written and refused later.
                table={name.replace("-", "_"): value for name, value
                       in reports.child_validity_header().items()}),
            # Intuit's documented layer (ProGuide Tables 9-11 to 9-19): what
            # it took out of the plan, the types it sends with no period, the
            # types it holds back for a documented-Required child the plan
            # does not supply, and where a measurement overrules it.
            "documented": dict(
                reports.documented_effect(),
                table={name.replace("-", "_"): value for name, value
                       in reports.DOCUMENTED_VALIDITY.facts.items()}),
            # The POSITIVE half, and the number a repeat run is judged by:
            # how many report types --
            # and how many requests -- go out on a shape QuickBooks has
            # already ANSWERED, against how many have never been measured.
            # A run whose `unmeasured` requests are 0 discovers nothing and
            # can refuse nothing but the company file's own feature gaps
            # (3250), because 3151/3152 are facts about QuickBooks' report
            # engine and are in the table once and for all.
            "shape_source": reports.shape_provenance(planned=self.planned_items),
            "stopped": self.stopped,
            "seconds": round(time.monotonic() - self.started, 1),
            "sidecar": {"file": REPORT_SIDECAR_NAME,
                        "lines": len(self.slices)},
            "grid": {} if grid is None else {
                "first_month": calendar.month_name[grid.first_month],
                "first_month_source": self.first_month_source,
                "first_fy": grid.first_fy, "last_fy": grid.last_fy,
                "months": len(grid.months()),
                "as_of_dates": len(grid.as_of_dates()),
                "from": grid.span()[0], "to": grid.span()[1],
            },
            "probe": {
                "types": len(probe_types),
                "requests": sum(measured["requests"] or 0
                                for measured in self.probe.values()),
                "worst_case": report_requests.probe_worst_case(),
                "budget": report_requests.PROBE_REQUEST_BUDGET,
                "candidates": len(report_requests.column_candidates()),
                "bounded": sorted(name for name, m in self.probe.items()
                                  if m.get("bounded")),
                "not_independent": sorted(
                    name for name, m in self.probe.items()
                    if m.get("independent") is False),
                "empty": sorted(name for name, m in self.probe.items()
                                if not m.get("columns")),
                "failed": sorted(name for name, m in self.probe.items()
                                 if m.get("failed")),
                # Types QuickBooks refused WHOLE for a fact about the company
                # file (3262 on a file with no payroll subscription): a
                # finished measurement, deliberately not one of
                # UNMEASURED_COLUMN_KEYS.
                "feature_gap": sorted(name for name, m in self.probe.items()
                                      if m.get("feature_gap") is not None),
                # The documented-restricted columns no type was asked for,
                # with the reason keys that say why (ProGuide pages 113-114).
                # The union over the types, because the per-type fallback can
                # exclude a column for a type the derivation did not -- and
                # the operator's question here is "which columns did this run
                # never ask anyone for".
                "excluded": sorted(
                    {column for m in self.probe.values()
                     for column in m.get("excluded_columns") or ()}),
                "excluded_reasons": sorted(
                    {m["excluded_reason"] for m in self.probe.values()
                     if m.get("excluded_reason")}),
                # `no_rows`: no probe period's answer had a row, so the
                # accepted set rests on the declared-set rule alone and the
                # value guard had nothing to check -- provisional, NOT one of
                # UNMEASURED_COLUMN_KEYS (every slice's own check is the
                # guard). `converged`: the types whose first accepted answer
                # mis-described its columns and whose set was narrowed until
                # it mapped; `column_map_broken` the columns that cost, over
                # all types; `periods` the months the probe could ask over.
                "no_rows": sorted(name for name, m in self.probe.items()
                                  if m.get("value_checked") is False),
                "converged": sorted(name for name, m in self.probe.items()
                                    if m.get("integrity") == "converged"),
                # The types whose converged set did NOT map over the
                # busiest month and were converged again there.
                "reconverged": sorted(name for name, m in self.probe.items()
                                      if m.get("confirmed") is False),
                # The confirmation died with the session;
                # the converged set was kept, unconfirmed.
                "unconfirmed": sorted(
                    name for name, m in self.probe.items()
                    if m.get("confirmed")
                    == report_requests.CONFIRMATION_DIED),
                # Converged to NO column (unmeasured,
                # one of UNMEASURED_COLUMN_KEYS), and the types measured to
                # answer without the `Blank` column (accepted, named).
                "converged_empty": sorted(
                    name for name, m in self.probe.items()
                    if m.get("integrity") == "converged"
                    and not m.get("columns")),
                "no_blank": sorted(
                    name for name, m in self.probe.items()
                    if m.get("integrity") == report_requests.NO_BLANK),
                # A proof column that would not map (unmeasured, loud).
                "required_broken": sorted(
                    name for name, m in self.probe.items()
                    if m.get("required_broken")),
                "column_map_broken": sorted(
                    {column for m in self.probe.values()
                     for column in m.get("broken_columns") or ()}),
                # The types whose set this invocation took from the
                # root (no probe request), and those whose re-probe failed
                # while the recorded set stood.
                "reused": sorted(name for name, m in self.probe.items()
                                 if m.get("reused")),
                "reprobe_failed": sorted(
                    name for name, m in self.probe.items()
                    if m.get("reprobe_failed")),
                "periods": ["%s/%s" % period for period in self.probe_periods],
            },
            "fiscal_year": dict(self.fiscal_year),
            # Row-sized from the records, or quarters and why not.
            "cash_ledger": dict(self.cash_ledger),
            "statuses": report_status_counts(None, aggregates),
        }


# ---------------------------------------------------------------------------
# Response -> JSON: generic and lossless, no per-type field mapping
# ---------------------------------------------------------------------------

def to_json(element):
    """An ElementTree element as JSON, losslessly and generically.

    Attributes keep their name under an "@" prefix, repeated child tags
    collapse into a list, text of an element that also has children or
    attributes lands in "#text", and a leaf is its text string. Text that
    follows a child element (mixed content) lands in that child's "#tail";
    whitespace-only text and tails are indentation and are dropped, so a
    pretty-printed response converts the same as a dense one. Nothing else
    is dropped and no field name is special-cased anywhere.
    """
    node = {}
    for key, value in element.attrib.items():
        node["@" + key] = value
    for child in element:
        converted = to_json(child)
        tail = child.tail or ""
        if tail.strip():
            # Mixed content. qbXML does not use it, but losing text silently
            # would be worse than a shape that says where it came from.
            if not isinstance(converted, dict):
                converted = {"#text": converted} if converted else {}
            converted["#tail"] = tail
        if child.tag in node:
            current = node[child.tag]
            if isinstance(current, list):
                current.append(converted)
            else:
                node[child.tag] = [current, converted]
        else:
            node[child.tag] = converted
    text = element.text or ""
    if not node:
        return text
    if text.strip():
        node["#text"] = text
    return node


def records_of(rs):
    """One record per *Ret element of a response, with its element name."""
    return [{"ret": ret.tag, "data": to_json(ret)} for ret in rs.rets]


def record_is_empty(record):
    """True for a record whose Ret carried not one child element.

    On the Rock Castle sample file every `PaycheckRet` and every
    `PayrollLiabilityCheckRet` comes back as `<XRet />` with status 0, so
    `to_json` gives the empty string -- a counted record with no content at
    all, which no count reconciliation can see."""
    return not isinstance((record or {}).get("data"), dict)


# ---------------------------------------------------------------------------
# Printing: the only thing that writes to stdout during a run
# ---------------------------------------------------------------------------

PRINT_SECTIONS = frozenset({"host", "company", "attachments", "reports"})
PRINT_UNITS = frozenset({"records", "files", "rows", "columns"})
# Letters and digits, and a DIGIT may lead: `Form1099CategoryAccountMapping`
# is a real qbXML type name and `1099Detail` is a real `GeneralDetailReportType`
# value, which the report phase prints. Still no space and no
# punctuation, so no record content can reach stdout through a type-name slot
# -- the guarantee is the character class and the length, never which
# character comes first (an amount carries a decimal point, a name a space).
_PRINT_TYPE_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9]{0,39}\Z")
_PRINT_SLICE_RE = re.compile(r"^[A-Za-z0-9_.-]{1,40}\Z")
# "<Type>.<Child>=<Value>", as `reports.child_validity_coverage()` spells a
# pair. Every part comes from our own tables, and the line checks it anyway.
_PRINT_VALIDITY_PAIR_RE = re.compile(
    r"^[A-Za-z0-9]{1,40}\.[A-Za-z0-9]{1,40}=[A-Za-z0-9.-]{1,40}\Z")


_PRINT_LOCK = threading.Lock()


class Printer:
    """Every console line of a run comes from here.

    There is deliberately no method that takes free text: a section name must
    be in PRINT_SECTIONS, a type name and a slice label must match a narrow
    regex, and counts and seconds are formatted as numbers. So no record
    content can reach stdout, whatever a caller passes.
    """

    def __init__(self, stream=None):
        self._stream = stream

    def _line(self, text):
        # One write per line under a lock, then a flush. The lock is because
        # the stall watch prints from its own thread and `print` writes the
        # text and the newline separately, so two threads could glue two lines
        # into one; the flush is because a backgrounded run's stdout is
        # block-buffered, which makes a long run look dead.
        stream = self._stream or sys.stdout
        with _PRINT_LOCK:
            stream.write(text + "\n")
            stream.flush()

    def section(self, name):
        if name not in PRINT_SECTIONS:
            raise ValueError("unknown section")
        self._line("[%s]" % name)

    def slice(self, type_name, label, count, seconds, unit="records"):
        if not _PRINT_TYPE_RE.match(str(type_name)):
            raise ValueError("not a type name")
        if not _PRINT_SLICE_RE.match(str(label)):
            raise ValueError("not a slice label")
        if unit not in PRINT_UNITS:
            raise ValueError("unknown unit")
        self._line("[%s] %s: %d %s, %ss" % (
            type_name, label, int(count), unit, round(float(seconds), 1)))

    def _names(self, names):
        """Type names for a summary line. Each one is checked against the
        type-name regex, so not even a hand-edited manifest can push record
        content through this line."""
        for name in names:
            if not _PRINT_TYPE_RE.match(str(name)):
                raise ValueError("not a type name")
        return ", ".join(str(name) for name in names)

    def reconcile(self, matched, total, mismatched, excused):
        """The one reconciliation line: counts and type names only."""
        text = "reconcile: %d/%d match, %d MISMATCH" % (
            int(matched), int(total), len(mismatched))
        if mismatched:
            text += ": " + self._names(mismatched)
        text += ", %d excused" % len(excused)
        self._line(text)

    def not_reconciled(self):
        self._line(NO_SPIKE_SUMMARY)

    def partial_not_reconciled(self, restrictions):
        """A narrowed extraction is not reconciled, and the line says which
        flag narrowed it. Only the known flag names can be printed."""
        for flag in restrictions:
            if flag not in RESTRICTION_FLAGS:
                raise ValueError("unknown restriction")
        self._line(PARTIAL_SUMMARY % ", ".join(restrictions))

    def error_classes(self, classes):
        """The error line. The known-gap count is printed even when it is the
        only thing there: a gap that stops being a gap (another company file
        enables the feature) must show up as a changed number, not vanish.

        The report counts are printed for the same reason and close the same
        hole from the other side: with every class of REPORT_CLASSES, plus the
        `done` ones, the line accounts for every report entry, so "we asked
        for nothing" and "it broke" can no longer read like "nothing was
        wrong".

        It takes the classification itself rather than one parameter per
        class, so a new class (`split`) reaches the line by being in
        REPORT_CLASSES and nowhere else -- the single point of change the
        table claims to be. The line stays as free-text-proof as the others:
        the words come from this module's own table and the values are
        formatted as integers.
        """
        parts = ["%d known gaps" % int(classes.get("known_gap") or 0),
                 "%d unexpected" % int(classes.get("unexpected") or 0)]
        for key in REPORT_CLASSES.values():
            if not key.endswith(_REPORT_CLASS_SUFFIX):
                raise ValueError("not a report class")
            parts.append("%d %s reports"
                         % (int(classes.get(key) or 0),
                            key[:-len(_REPORT_CLASS_SUFFIX)]))
        self._line("errors: " + ", ".join(parts))

    def crosscheck(self, journal, trial_balance, trial_balance_cash=None):
        """The cross-check lines: counts and reason keys only.

        A section that was not checked prints why, from
        `crosscheck.NOT_CHECKED` -- never silence, because "we compared
        nothing" must not look like "everything agreed".
        """
        for name, section in (("journal", journal),
                              ("trial-balance", trial_balance),
                              ("trial-balance-cash", trial_balance_cash)):
            if not isinstance(section, dict):
                continue
            if not section.get("checked"):
                reason = section.get("reason")
                if reason not in crosscheck.NOT_CHECKED:
                    raise ValueError("unknown cross-check reason")
                self._line("%s: not checked (%s)"
                           % (name, crosscheck.NOT_CHECKED[reason]))
            elif name == "journal":
                balance = section.get("balance") or {}
                slices = section.get("slices") or {}
                # The unreadable count is on the line and not only in the
                # reasons: "0 slices read" with no second number reads like
                # an empty ledger, where it may mean every slice answered
                # and none of them could be read.
                self._line(
                    "journal: %d slices read, %d unreadable, %d TxnIDs "
                    "named, %d matched, %d NOT EXTRACTED, %d of ours in no "
                    "Journal slice, %d unbalanced"
                    % (int(slices.get("read") or 0),
                       int(slices.get("unreadable") or 0),
                       int(section.get("report_txns") or 0),
                       int(section.get("matched") or 0),
                       int(section.get("journal_only") or 0),
                       int(section.get("records_only") or 0),
                       int(balance.get("unbalanced") or 0)))
                posting = section.get("posting_pass") or {}
                if posting.get("status") in ("read", "incomplete"):
                    self._line(
                        "posting-pass: %d posting transactions (QuickBooks' "
                        "own TransactionQuery), %d in the Journal, %d ABSENT%s"
                        % (int(posting.get("txns") or 0),
                           int(posting.get("in_journal") or 0),
                           int(posting.get("absent") or 0),
                           "" if posting.get("status") == "read"
                           else ", pass INCOMPLETE"))
            else:
                form = section.get("form")
                if form not in crosscheck.WINDOWS:
                    raise ValueError("unknown cross-check form")
                self._line(
                    "%s: %d slices, %d accounts compared, "
                    "%d MISMATCH (%s form)"
                    % (name,
                       int(section.get("slices", {}).get("compared") or 0),
                       int(section.get("compared") or 0),
                       int(section.get("mismatched") or 0), form))

    def records_without_content(self, counts, proof=None):
        """The record types whose records came back EMPTY, by name, and
        where their content was read instead. Type names and counts only.

        `proof` ({type: `empty_shell_proof`}) says which types are
        proven read elsewhere (they do not fail the run) and which are not
        (and why); without it the line says nothing about either."""
        txn = set(txn_bearing_types())
        proof = proof if isinstance(proof, dict) else {}
        parts, proven, unproven = [], [], []
        for name, count in counts.items():
            if not _PRINT_TYPE_RE.match(str(name)):
                raise ValueError("not a type name")
            parts.append("%s %d" % (name, int(count)))
            item = proof.get(name)
            if isinstance(item, dict) and item.get("proven_elsewhere") is True:
                proven.append("%s %d/%d" % (
                    name, int(item["in_journal"]), int(item["records"])))
            elif isinstance(item, dict):
                why = str(item.get("why"))
                if why not in EMPTY_SHELL_WHY:
                    raise ValueError("unknown reason")
                unproven.append("%s (%s)" % (name, EMPTY_SHELL_WHY[why]))
        text = ("records: WITHOUT CONTENT (status 0, empty Ret): "
                + ", ".join(parts))
        if set(counts) & txn:
            text += ("; those transactions' content was read from "
                     "TransactionQuery's line rows (json/Transaction.ndjson) "
                     "and QuickBooks' Journal")
        if set(counts) - txn:
            text += "; for the other types nothing else carries it"
        if proven:
            text += ("; PROVEN read elsewhere (every record an empty shell, "
                     "every TxnID in the rows and matched in the Journal), "
                     "so these do not fail the run: " + ", ".join(proven))
        if unproven:
            text += ("; NOT proven read elsewhere, so the run fails: "
                     + ", ".join(unproven))
        self._line(text)

    def report_emptiness(self, emptiness):
        """The report types whose `done` slices carried no data row
        where the records say rows exist -- the gated ones fail the run, the
        `records_dated` ones are findings. Type names, counts and the fixed
        words of `EMPTINESS_BASIS_WORDS` only; nothing when there is none."""
        failing, findings, unknown = [], [], []
        for name, item in (emptiness or {}).items():
            if not _PRINT_TYPE_RE.match(str(name)) or not isinstance(
                    item, dict):
                raise ValueError("not a type name")
            basis = item.get("basis")
            if basis not in EMPTINESS_BASES:
                raise ValueError("unknown basis")
            count = int(item.get("expected_empty") or 0)
            if count:
                text = "%s %d of %d slices (%s)" % (
                    name, count, int(item.get("slices") or 0),
                    EMPTINESS_BASIS_WORDS[basis])
                (failing if basis in EMPTINESS_GATED_BASES
                 else findings).append(text)
            if int(item.get("unknown") or 0):
                owed = int(item.get("unknown_expected") or 0)
                text = "%s %d" % (name, int(item["unknown"]))
                if owed and basis in EMPTINESS_GATED_BASES:
                    text += (" (%d where the records say rows exist, so the "
                             "run fails)" % owed)
                unknown.append(text)
        if failing:
            self._line("reports: EMPTY where the records say rows exist "
                       "(done, no DataRow), so the run fails: "
                       + ", ".join(failing))
        if findings:
            self._line("reports: empty although transactions are dated in "
                       "the period (a finding: nothing measures which of "
                       "them the report renders, so it fails nothing): "
                       + ", ".join(findings))
        if unknown:
            self._line("reports: data rows NOT countable (no data_rows on the "
                       "line and its stored response unreadable): "
                       + ", ".join(unknown))

    def report_filter(self, checks):
        """Event-dated types whose answers named
        another window, or none we can read. Type names and counts only;
        nothing when every checked answer named the window asked."""
        other, unreadable = [], []
        for name, item in (checks or {}).items():
            if not _PRINT_TYPE_RE.match(str(name)) or not isinstance(
                    item, dict):
                raise ValueError("not a type name")
            if int(item.get("other_window") or 0):
                other.append("%s %d of %d slices" % (
                    name, int(item["other_window"]),
                    int(item.get("checked") or 0)))
            if int(item.get("unreadable") or 0):
                unreadable.append("%s %d of %d slices" % (
                    name, int(item["unreadable"]),
                    int(item.get("checked") or 0)))
        if other:
            self._line("reports: FILTER NOT HONOURED (the subtitle names "
                       "another entered/last-modified window than the "
                       "request's), so the run fails: " + ", ".join(other))
        if unreadable:
            self._line("reports: filter NOT VERIFIABLE (no subtitle, or not "
                       "an Entered/Last Modified window this tool reads), so "
                       "the run fails: " + ", ".join(unreadable))

    def crosscheck_failed(self, reasons):
        """The line a run whose cross-checks did not agree ends on. Only the
        keys of `crosscheck.CROSSCHECK_REASONS` can be printed."""
        for key in reasons:
            if key not in crosscheck.CROSSCHECK_REASONS:
                raise ValueError("unknown reason")
        self._line("verify: FAILED, QuickBooks' own ledger does not agree: "
                   + "; ".join(crosscheck.CROSSCHECK_REASONS[key]
                               for key in reasons))

    def child_validity(self, coverage):
        """How much of the report plan rests on a measurement, and how much
        on an untested assumption.

        It is printed on every run that plans reports, not only when
        something is wrong, for the same reason the known-gap count is: the
        difference between "QuickBooks accepted this child for this type" and
        "nobody has ever asked" is invisible in a response and invisible to
        the XSD gate, so the only way it stays visible is a number on every
        run that changes when the measurement changes.

        Counts and type/child names from our own tables only.
        """
        text = ("child-validity: %d of %d (type, child) pairs measured "
                "accepted, %d never measured"
                % (int(coverage.get("accepted") or 0),
                   int(coverage.get("pairs") or 0),
                   int(coverage.get("unmeasured") or 0)))
        shapes = coverage.get("types_refused_whole_shape") or []
        if shapes:
            text += (", %d report types refused in every shape planned (%s)"
                     % (len(shapes), self._names(shapes)))
        refused = coverage.get("refused_planned") or []
        if refused:
            for pair in refused:
                if not _PRINT_VALIDITY_PAIR_RE.match(str(pair)):
                    raise ValueError("not a (type, child) pair")
            text += (", %d STILL PLANNED that QuickBooks refused or Intuit "
                     "documents as invalid: %s"
                     % (len(refused), ", ".join(str(pair)
                                                for pair in refused)))
        self._line(text)

    def columns_unmeasured(self, names):
        """The report types whose accepted column set was not measured
        to the end, named at the END of the run.

        The probe's own per-type lines are thousands of lines further up by the
        time the run finishes, and the thing an operator acts on is the list.
        Type names only, through the same check as every other name line.
        """
        self._line("columns: NOT MEASURED to the end for %d report types: %s"
                   % (len(names), self._names(names)))

    def required_broken(self, broken):
        """Per report type, the proof columns (`crosscheck.READ_COLUMNS`)
        that would not map even alone. Schema names from our own table."""
        parts = []
        for name, columns in sorted(broken.items()):
            if not _PRINT_TYPE_RE.match(str(name)) or any(
                    column not in crosscheck.READ_COLUMNS
                    for column in columns):
                raise ValueError("not a type or a proof column")
            parts.append("%s %s" % (name, "+".join(columns)))
        self._line("columns: proof columns QuickBooks would not map, so the "
                   "completeness proofs cannot key on them: "
                   + ", ".join(parts))

    def learned(self, report_type, child, value, code):
        """The run learned that QuickBooks refuses this child (or this
        value of it) for this report type. Names from the schema's own
        vocabulary only (`sanitized_learned` checked them)."""
        if not (_PRINT_TYPE_RE.match(str(report_type))
                and _PRINT_TYPE_RE.match(str(child))
                and _PRINT_SLICE_RE.match(str(value))):
            raise ValueError("not a type/child/value name")
        self._line("[%s] learned: QuickBooks refused %s %s (status %d); it is "
                   "no longer sent to this type, and the refused slice is "
                   "asked again without it"
                   % (report_type, child, value, int(code)))

    def column_probe_gap(self, names):
        """Types with a slice answered status 1000 that carried a
        column set. A fixed text and type names."""
        self._line(
            "reports: STATUS 1000 on a request carrying IncludeColumn, in %d "
            "report types: %s -- 1000 names no element, so the probe cannot "
            "have learned which column QuickBooks refused (a probe month "
            "with no row answers 0). If the same request answers without "
            "IncludeColumn this is a PROBE GAP: measure the column and add "
            "it to reports.MEASURED_COLUMN_REFUSALS"
            % (len(names), self._names(names)))

    def our_refusals(self, names, kind="ours"):
        """The report types with a slice still refused for a request of
        ours (or with an unclassified code) at the END of the run, by name."""
        what = {"ours": "for a request of ours, not corrected by the run",
                "unclassified": "with a status code nobody has classified",
                # Named, still sent every run, fails nothing.
                "documented": ("for a combination Intuit documents as "
                               "invalid (ProGuide page 106: a Balance Sheet "
                               "budget takes BudgetCriterion Accounts only; "
                               "still sent, code recorded)")}
        if kind not in what:
            raise ValueError("unknown refusal kind")
        self._line("reports: REFUSED %s, in %d report types: %s"
                   % (what[kind], len(names), self._names(names)))

    def session_lost(self, root=None, service_stopped=False,
                     service_pending=None):
        """A dead session could not be reopened, so the run stopped.
        Fixed text plus the checked root, like the crash line: the recovery
        names Don't Send and forbids Send, and the unattended authorization
        is the admin's to grant -- the tool never grants or changes it."""
        text = ("!! SESSION LOST: QuickBooks could not be reopened on the "
                "company file this run started on, so the run stopped. If its "
                "Unrecoverable Error dialog is on screen, click Don't Send -- "
                "never Send. Then open QuickBooks and the same company file, "
                "log in, and ")
        text += _continue_clause(root)
        text += (". So that a future crash recovers by itself, authorize "
                 "unattended access once, " + UNATTENDED_SETUP + ".")
        if service_stopped is True:
            # The cause, when the service was read stopped at that
            # moment. Fixed text from qbxml, never a message.
            text += " " + qbxml.service_cause_line(qbxml.SERVICE_STOPPED)
        elif service_pending in qbxml.PENDING_WORDS:
            # The state, named, when it was still changing state.
            text += " " + qbxml.service_cause_line(qbxml.SERVICE_PENDING,
                                                   service_pending)
        self._line(text)

    def held_back(self, needs):
        """The report types NOT SENT because Intuit documents a
        child as Required for them that this plan does not supply, at the
        END of the run. Type and child names from our own tables only."""
        for name, child in needs.items():
            if not (_PRINT_TYPE_RE.match(str(name))
                    and _PRINT_TYPE_RE.match(str(child))):
                raise ValueError("not a type/child name")
        self._line("reports: %d report types NOT SENT, a child Intuit "
                   "documents as Required is not supplied: %s"
                   % (len(needs), ", ".join("%s needs %s" % item
                                            for item in sorted(needs.items()))))

    def cash_ledger(self, slices, source, cap):
        """How the Cash GeneralLedger is sliced, before its first
        request: row-sized from the records, or quarters and why not.
        Counts and fixed reason keys only."""
        if source not in CASH_SLICING_SOURCES:
            raise ValueError("not a Cash GeneralLedger slicing source")
        if source == CASH_SLICING_RECORDS:
            self._line("cash ledger: %d row-sized slices inside the fiscal "
                       "years (forecast from the extracted transactions' "
                       "posting lines, cap %d rows)" % (int(slices), int(cap)))
            return
        self._line("cash ledger: %d fiscal quarters -- no row forecast "
                   "(%s), so the slices are not row-sized"
                   % (int(slices), source))

    def columns_refused(self, report_type, refused):
        """The columns QuickBooks was measured to refuse for one type,
        which no request of that type carries. `refused` is
        {IncludeColumn value: status code}; names and codes only, both
        checked against the vendored vocabulary like every other line."""
        known = set(reports.column_values()["IncludeColumn"])
        if not _PRINT_TYPE_RE.match(str(report_type)):
            raise ValueError("not a report type name")
        for column, code in refused.items():
            if column not in known:
                raise ValueError("not an IncludeColumn value")
            if not isinstance(code, int) or isinstance(code, bool):
                raise ValueError("not a status code")
        self._line(
            "[%s] columns: %d never asked for (%s) -- QuickBooks answered "
            "status %s to each (measured; reports.MEASURED_COLUMN_REFUSALS)"
            % (report_type, len(refused), ", ".join(refused),
               ", ".join(str(code) for code in sorted(set(refused.values())))))

    def columns_excluded(self, columns, candidates, capabilities):
        """The documented-restricted columns the probe will not ask for.

        Printed BEFORE the probe's first request, because this is the line
        that explains an accepted set that is short of a column -- and the
        absence of such a line would make an empty column set look
        like a measurement rather than a broken probe.

        Free text cannot reach it: a column name must be a value of the
        vendored `IncludeColumn` enumeration and a capability name must be a
        key of `reports.COLUMN_CAPABILITIES`, which is the same rule as the
        type-name regex on every other line here.
        """
        known = set(reports.column_values()["IncludeColumn"])
        for column in columns:
            if column not in known:
                raise ValueError("not an IncludeColumn value")
        for capability in capabilities:
            if capability not in reports.COLUMN_CAPABILITIES:
                raise ValueError("not a column capability")
        self._line(
            "columns: %d of %d candidates are never asked for on this "
            "company file (%s), because it has no %s -- Intuit's %s says one "
            "such column fails the whole request"
            % (len(columns), int(candidates), ", ".join(columns),
               ", ".join(capabilities), reports.PROGUIDE))

    def columns_changed(self, names, slices):
        """The report types whose stored slices carry another column
        set than this run's probe measured, with how many slices that is.

        Type names and a count only. The count is the actionable part: it is
        how many slices to re-ask with `--reports-only`.
        """
        self._line("columns: CHANGED since the stored slices for %d report "
                   "types (%d slices): %s"
                   % (len(names), int(slices), self._names(names)))

    def unverified(self, reasons):
        """The line a full run that checked nothing ends on.

        Only the keys of UNVERIFIED_REASONS can be printed, so this line
        carries no free text either."""
        for key in reasons:
            if key not in UNVERIFIED_REASONS:
                raise ValueError("unknown reason")
        self._line("verify: FAILED, a full run must check itself: "
                   + "; ".join(UNVERIFIED_REASONS[key] for key in reasons))

    def stall(self, key, seconds, root=None):
        """The stall line: no slice has been recorded for `seconds`.

        Deliberately the loudest line this printer can emit, because the
        cost of a QuickBooks crash is not the crash
        -- it is the hours nobody notices. It names the three things an
        operator acts on: which slice the run was on, how long the silence has
        been, and the command that recovers it.

        The same no-free-text rule as every other line here. The slice key is
        a sidecar key (`[A-Za-z0-9_]`, the manifest's own map-key alphabet)
        optionally followed by `:<record slice label>`, which is the only two
        shapes `StallWatch` is ever given; the seconds are formatted as an
        integer. The root is `main()`'s own `--out`/`--resume`/`--reports-only`
        argument, which `is_local_path` and `refuse_root` have already
        accepted, and `main()` already prints it verbatim on the `manifest:`
        line -- it is checked again here against a plain drive-letter spelling
        so that nothing with a newline in it can turn one line into two. A
        root that does not match loses the resume clause rather than raising:
        a stall line is printed while QuickBooks is already in trouble, and
        killing the run over the formatting of its own path would be the worse
        failure.
        """
        if not _STALL_KEY_RE.match(str(key)):
            raise ValueError("not a slice key")
        text = ("!! STALL: no answer from QuickBooks for %ds, %s in flight. "
                "QuickBooks may have crashed -- look at its window for an "
                "Unrecoverable Error dialog" % (int(seconds), key))
        if root is RUN_AGAIN or (root is not None
                                 and _STALL_ROOT_RE.match(str(root))):
            text += (", dismiss it with Don't Send (never Send), then kill "
                     "this run and " + _continue_clause(root))
        self._line(text)

    def crashed(self, key=None, root=None):
        """The crash line: QuickBooks' own crash dialog is on screen.

        Fixed text plus the same two checked values as the stall line (the
        key may be None: QuickBooks can die between requests). The recovery
        names **Don't Send** and forbids Send, because Send transmits data
        about the company file to Intuit.

        Once the dialog is gone the blocked call returns and the run
        recovers by itself where QuickBooks allows it -- it reopens on the
        accepted company file (unattended mode, if the admin authorized it)
        and asks the slice in flight smaller -- or stops with the SESSION
        LOST line. Killing the run stays safe: the slice in flight was
        recorded the moment this dialog was seen (`IN_FLIGHT_NAME`), so the
        resume asks it smaller too."""
        if key is not None and not _STALL_KEY_RE.match(str(key)):
            raise ValueError("not a slice key")
        text = ("!! CRASHED: QuickBooks is showing its Unrecoverable Error "
                "dialog")
        if key is not None:
            text += " (%s in flight)" % key
        text += (". Click Don't Send -- never Send, which transmits company "
                 "data to Intuit. The run then reopens QuickBooks on this "
                 "company file by itself if it is authorized for unattended "
                 "access, and otherwise stops with the recovery steps; if it "
                 "stays blocked, kill it, reopen QuickBooks and the same "
                 "company file, and ")
        text += _continue_clause(root)
        self._line(text)

    def crash_recovery(self, step, key=None, root=None, pid=None,
                       seconds=None, count=None):
        """What the automatic crash recovery did, one line per
        step. Fixed text plus checked values only: the slice key (the stall
        line's alphabet), a process id and a whole number of seconds -- never
        a window title, because other windows' titles can carry document
        names. `step` is one of `CRASH_RECOVERY_STEPS`."""
        if step not in CRASH_RECOVERY_STEPS:
            raise ValueError("unknown recovery step")
        if key is not None and not _STALL_KEY_RE.match(str(key)):
            raise ValueError("not a slice key")
        if step == "dont_send":
            text = ("!! CRASHED: QuickBooks is showing its Unrecoverable "
                    "Error dialog")
            if key is not None:
                text += " (%s in flight)" % key
            text += ("; clicked Don't Send automatically (never Send, which "
                     "transmits company data to Intuit). The run reopens "
                     "QuickBooks on this company file by itself and asks "
                     "that request smaller (--no-auto-recover turns this "
                     "off)")
        elif step == "acknowledged":
            text = ("!! CRASHED: clicked the one button of Windows' "
                    "terminate box for QBW.EXE after Don't Send (QuickBooks "
                    "is terminating)")
        elif step == "acknowledged_message":
            text = ("!! CRASHED: clicked OK on QuickBooks' Desktop "
                    "Information message after Don't Send")
        elif step == "ack_unverified":
            text = ("!! CRASHED: Windows left its \"QBW.EXE - ...\" box on "
                    "screen after Don't Send (it did not close when "
                    "LedgerFerry clicked OK); click OK on it -- it only "
                    "closes that message, QuickBooks' data is not affected")
        elif step == "acknowledged_earlier":
            text = ("!! CRASHED earlier: clicked OK on Windows' terminate box "
                    "for QBW.EXE left on screen by an earlier crash, and it "
                    "closed (Windows shows these boxes one at a time, so it "
                    "held back this crash's box)")
        elif step == "acknowledged_queued":
            text = ("!! CRASHED: clicked OK on Windows' terminate box for "
                    "QBW.EXE that was queued behind an earlier crash's, and "
                    "it closed (whether it was this crash's own is not "
                    "known: QuickBooks did not exit)")
        elif step == "leftover_acknowledged":
            boxes = int(count if count is not None else 1)
            text = ("!! CRASHED earlier: Windows' terminate box for QBW.EXE "
                    "was still on screen at the end of the run; clicked its "
                    "one button (OK) and it closed (%d box%s in all: Windows "
                    "shows them one at a time)"
                    % (boxes, "" if boxes == 1 else "es"))
        elif step == "leftover":
            text = LEFTOVER_BOX_LINE
        else:
            text = ("!! CRASHED: QuickBooks (process %d) neither exited nor "
                    "answered within %ds after Don't Send"
                    % (int(pid), int(seconds)))
            if step == "terminated":
                text += (", so that process was ended; the run reopens "
                         "QuickBooks on this company file by itself")
            else:
                text += (" and could not be ended: end QBW.EXE in Task "
                         "Manager, or kill this run and ")
                text += _continue_clause(root)
        self._line(text)


# The `root` the recovery lines are given while no extract root exists yet
# (the count before a fresh run): the recovery is to run the same command
# again, since there is nothing to resume.
RUN_AGAIN = object()


def _continue_clause(root):
    """How the recovery lines end: resume the checked root, or -- before a
    fresh run's root exists (`RUN_AGAIN`) -- run the same command again."""
    if root is RUN_AGAIN:
        return "run the same command again"
    return "continue with: ledgerferry extract --resume %s" % (
        root if root is not None and _STALL_ROOT_RE.match(str(root))
        else "<root>")


# The end-of-run line for a terminate box still on screen (the window shows
# it in plain words: `gui.LEFTOVER_BOX_PREFIX`).
LEFTOVER_BOX_LINE = (
    "!! CRASHED earlier: QuickBooks left Windows' \"QBW.EXE - ...\" message "
    "on screen; click OK on it (it only closes the message, QuickBooks' "
    "data is not affected)")

# The steps `Printer.crash_recovery` can report.
CRASH_RECOVERY_STEPS = frozenset(
    ("dont_send", "acknowledged", "acknowledged_earlier",
     "acknowledged_queued", "acknowledged_message", "ack_unverified", "leftover_acknowledged",
     "leftover", "terminated", "not_terminated"))


# A sidecar/report key, optionally with a record slice label after it. Both
# halves are the alphabets their producers already enforce: report keys and
# sub-slice keys through `_SIDECAR_KEY_RE`, record slice labels through
# `slice_label()`/`spike._MAP_KEY_RE`.
_STALL_KEY_RE = re.compile(r"\A[A-Za-z0-9_]{1,80}(:[A-Za-z0-9_]{1,60})?\Z")
# A plain local drive-letter path with no newline in it. Lexical on purpose:
# `is_local_path` probes the filesystem, and this check runs on a line printed
# because the machine is already misbehaving.
_STALL_ROOT_RE = re.compile(r"\A[A-Za-z]:\\[^\r\n]{0,240}\Z")


# QuickBooks' crash dialog, as measured on QuickBooks Desktop Enterprise
# 24.0: a top-level window of class `#32770` titled exactly "QuickBooks -
# Unrecoverable Error", buttons "&Send" and "&Don't Send", showing code
# 30674 10300. After "Don't Send" a second `#32770` -- Windows' hard-error
# box, owned by csrss.exe and titled "[<window title>: ]QBW.EXE - ..." (see
# TERMINATE_BOX_*)
# -- says "Aborting Application: QuickBooks is now terminating" with one
# button (the localized "OK"). It is not matched here; `CrashRecovery`
# acknowledges it.
#
# The title is QuickBooks' own text and is locale- and version-dependent. A
# different spelling on another machine makes this match nothing, which
# degrades to the plain stall line at the threshold -- never to silence.
CRASH_DIALOG_CLASS = "#32770"
CRASH_DIALOG_TITLE = "QuickBooks - Unrecoverable Error"


def top_level_windows():
    """[(class name, title)] of every top-level window, read-only.

    Pure Win32 (`EnumWindows`, `GetClassNameW`, `GetWindowTextW`) on its own
    `WinDLL` instance, so no shared function prototype is touched. No COM. For
    a window owned by another process `GetWindowTextW` returns the stored
    caption without sending that window a message, so a hung QuickBooks
    cannot block the caller. The list lives for one call and is never printed
    or stored: other applications' titles can carry document names. Returns
    [] off Windows and on any failure.
    """
    if sys.platform != "win32":
        return []
    try:
        from ctypes import wintypes
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.GetClassNameW.argtypes = (wintypes.HWND, wintypes.LPWSTR,
                                         ctypes.c_int)
        user32.GetWindowTextW.argtypes = (wintypes.HWND, wintypes.LPWSTR,
                                          ctypes.c_int)
        proc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND,
                                  wintypes.LPARAM)
        user32.EnumWindows.argtypes = (proc, wintypes.LPARAM)
        class_buffer = ctypes.create_unicode_buffer(256)
        title_buffer = ctypes.create_unicode_buffer(512)
        found = []

        def visit(hwnd, _lparam):
            user32.GetClassNameW(hwnd, class_buffer, len(class_buffer))
            user32.GetWindowTextW(hwnd, title_buffer, len(title_buffer))
            found.append((class_buffer.value, title_buffer.value))
            return True

        user32.EnumWindows(proc(visit), 0)
        return found
    except Exception:
        return []


def crash_dialog_open(desktop=None):
    """True while QuickBooks' measured crash dialog is a top-level window.
    Exact match on class AND title; anything else is False. With a
    `desktop` (a test seam, see `Win32Desktop`) its windows are read
    instead of the real ones."""
    if desktop is not None:
        windows = [(window.window_class, window.title)
                   for window in desktop.windows()]
    else:
        windows = top_level_windows()
    return any(window_class == CRASH_DIALOG_CLASS
               and title == CRASH_DIALOG_TITLE
               for window_class, title in windows)


# ---------------------------------------------------------------------------
# The automatic crash recovery
# ---------------------------------------------------------------------------
#
# When the watch sees the crash dialog (and `--no-auto-recover` was not
# given), the tool clicks Don't Send itself -- never Send, which transmits
# company data to Intuit -- acknowledges the one-button "QuickBooks is now
# terminating" dialog that follows, and, when QuickBooks then neither exits
# nor answers (a background `QBW.EXE -Embedding` instance stays at 0 CPU for
# minutes after Don't Send, with no second dialog, and the blocked
# ProcessRequest never returns), ends THAT process -- the pid owning the
# crash dialog, held by a process handle from the first look, never by
# image name. The run's own reopen (path first, unattended mode) then
# starts QuickBooks again.
#
# What it never does: send WM_CLOSE to any QuickBooks window (measured: it
# closes the whole application), touch a window of another process, type
# anything, or print a window title other than the two fixed ones.
QB_PROCESS_IMAGE = "qbw.exe"
BUTTON_CLASS = "Button"
DONT_SEND_CAPTION = "Don't Send"
# What follows Don't Send: the "Aborting Application: QuickBooks is now
# terminating" box is NOT QuickBooks' window but a Windows hard-error box --
# top-level `#32770` owned by csrss.exe, titled "QBW.EXE - <localized text>"
# (the prefix "QBW.EXE - " is the stable part), with exactly ONE `Button`
# (the localized "OK"). When the crashed QuickBooks had a titled window,
# Windows puts that title and ": " in front (measured: "QuickBooks: QBW.EXE
# - <localized text>"), so that one optional prefix is accepted too; the
# localized text after the dash is never compared. The owner is identified
# WITHOUT opening csrss.exe (a non-elevated process may not: error 5): its
# pid must be `ntdll!CsrGetProcessId()`, the csrss of this process's own
# Windows session, and that session must be the crashed QuickBooks' one. At the same moment QuickBooks itself shows a
# `MauuiMessage` (sic) titled "QuickBooks Desktop Information" ("The company
# file cannot be closed at this time because there is another application
# ... using it") with one `MauiPushButton` "OK". Those two are acknowledged
# -- exactly one candidate each, one button each -- and no other window of
# any process is ever clicked.
TERMINATE_BOX_CLASS = "#32770"
TERMINATE_BOX_TITLE_PREFIX = "QBW.EXE - "
# What Windows puts between the crashed process's window title and the
# caption above.
TERMINATE_BOX_TITLE_SEPARATOR = ": "
# One "<image>.EXE - " segment of a hard-error caption: at the start of the
# title, or after a window title and ": ". The window title is the crashed
# program's own text, so it can itself carry such a segment; a title with
# more than one is ambiguous and refused.
_TERMINATE_BOX_IMAGE_RE = re.compile(r"(?:\A|: )([^:]+?)\.exe - ",
                                     re.IGNORECASE)
QB_MESSAGE_CLASS = "MauuiMessage"
QB_MESSAGE_TITLE = "QuickBooks Desktop Information"
QB_MESSAGE_BUTTON_CLASS = "MauiPushButton"
QB_MESSAGE_BUTTON_CAPTION = "OK"
# While the session is being reopened the stall threshold is raised by this
# much instead of being switched off. An unattended launch can spend over two
# minutes inside one BeginSession; 300 s is twice that with margin, and a
# reopen that hangs past threshold + 300 s is the silence the watch exists
# to end, so it is still named.
REOPEN_LAUNCH_ALLOWANCE_SECONDS = 300.0
# The bounds, measured from the Don't Send click. A visible QuickBooks shows
# its terminating dialog at once and exits on its button; the background one
# never moves, so a minute is a long margin over the first and a cheap wait
# for the second (a slice that died costs a relaunch of minutes anyway).
AUTO_RECOVER_ACK_SECONDS = 30.0
AUTO_RECOVER_EXIT_SECONDS = 60.0
AUTO_RECOVER_KILL_SECONDS = 30.0
AUTO_RECOVER_POLL_SECONDS = 1.0
# A click on a button is only reported once its window is gone, looked for
# this long: a posted click is not always acted on (seen once on the
# terminate box, cause not established), so it is verified.
AUTO_RECOVER_VERIFY_SECONDS = 3.0
AUTO_RECOVER_VERIFY_POLL_SECONDS = 0.1
# Windows shows the terminate boxes one at a time: a box raised while another
# is on screen waits in a queue and appears only once that one is closed
# (measured: the next box was on screen within 3 s of a click). So closing one
# is followed by a look for the next for this long, and at most this many are
# answered in one go.
AUTO_RECOVER_NEXT_BOX_SECONDS = 3.0
AUTO_RECOVER_MAX_BOXES = 30

# The QuickBooks owner checks compare FULL image paths, not basenames, so a
# program named QBW.EXE somewhere a user can write cannot pass.
# QuickBooks Desktop installs under "<Program Files>\Intuit" (for example
# C:\Program Files\Intuit\QuickBooks Enterprise Solutions 24.0\QBW.EXE);
# Program Files is writable by administrators only, which is
# the property that matters, and the roots are read from this process's own
# environment (both Program Files folders) rather than from the registry or
# the COM server entry, which a per-user registration can redirect.
QB_INSTALL_SUBDIR = "Intuit"


def quickbooks_install_roots():
    """The directories a genuine QBW.EXE lives under (normcased)."""
    roots = []
    for name in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"):
        base = os.environ.get(name)
        if base:
            roots.append(os.path.normcase(os.path.join(base,
                                                       QB_INSTALL_SUBDIR)))
    if not roots:
        roots.append(os.path.normcase(r"C:\Program Files\Intuit"))
    return sorted(set(roots))


def is_terminate_box_title(title):
    """True for the title of Windows' terminate box for QBW.EXE:
    "QBW.EXE - ..." or "<non-empty window title>: QBW.EXE - ...". The image
    the box is about is its "<image>.EXE - " segment; there must be exactly
    one (at the start or after ": ") and it must name QBW.EXE (any case), so
    another program's box whose window title carries ": QBW.EXE - " is
    refused. The localized text after the dash is not compared."""
    if not isinstance(title, str):
        return False
    segments = list(_TERMINATE_BOX_IMAGE_RE.finditer(title))
    if len(segments) != 1:
        return False
    segment = segments[0]
    if segment.start() == 0 and title.startswith(
            TERMINATE_BOX_TITLE_SEPARATOR):
        return False            # ": QBW.EXE - ...": no window title
    return (segment.group(1) + ".exe").upper() == QB_PROCESS_IMAGE.upper()


def is_quickbooks_image(path):
    """True for a full path to QBW.EXE under a QuickBooks install root."""
    if not isinstance(path, str) or not os.path.isabs(path):
        return False
    text = os.path.normcase(path)
    if os.path.basename(text) != QB_PROCESS_IMAGE:
        return False
    return any(text.startswith(root.rstrip("\\/") + os.sep)
               for root in quickbooks_install_roots())


Window = collections.namedtuple(
    "Window", "hwnd window_class title pid visible")


class NullDesktop:
    """A desktop with nothing on it: off Windows, and what the suite installs
    so that no test can ever read, click or end a real window or process."""

    def windows(self):
        return []

    def children(self, _hwnd):
        return []

    def session_id(self, _pid):
        return None

    def csrss_pid(self):
        return None

    def is_window(self, _hwnd):
        return False

    def click(self, _hwnd):
        return False

    def open_process(self, _pid, terminate=True):
        return None


class _Win32Process:
    """One process handle, opened once: the image check, the wait and the
    termination all go through it, so a pid reused after QuickBooks exited
    can never be the one that is ended."""

    _WAIT_OBJECT_0 = 0x00000000

    def __init__(self, kernel32, handle, can_terminate):
        self._kernel32 = kernel32
        self._handle = handle
        self._can_terminate = can_terminate

    def image(self):
        """The process's full image path, or None."""
        try:
            from ctypes import wintypes
            buffer = ctypes.create_unicode_buffer(1024)
            size = wintypes.DWORD(len(buffer))
            if not self._kernel32.QueryFullProcessImageNameW(
                    self._handle, 0, buffer, ctypes.byref(size)):
                return None
            return buffer.value or None
        except Exception:
            return None

    def wait(self, seconds):
        """True once the process has exited (waits up to `seconds`)."""
        try:
            milliseconds = max(int(float(seconds) * 1000), 0)
            return (self._kernel32.WaitForSingleObject(
                self._handle, milliseconds) == self._WAIT_OBJECT_0)
        except Exception:
            return False

    def terminate(self):
        if not self._can_terminate:
            return False
        try:
            return bool(self._kernel32.TerminateProcess(self._handle, 1))
        except Exception:
            return False

    def close(self):
        handle, self._handle = self._handle, None
        if handle:
            with contextlib.suppress(Exception):
                self._kernel32.CloseHandle(handle)


class Win32Desktop:
    """The real desktop, through Win32 on its own `WinDLL` instances (no
    shared prototype is touched, no COM). Every method fails closed: an
    exception answers "nothing" (no window, no click, no process).

    Reading a child control's caption in another process is a WM_GETTEXT
    sent with `SendMessageTimeoutW(SMTO_ABORTIFHUNG)` -- the documented way
    (`GetWindowTextW` does not read another process's controls) -- so a hung
    QuickBooks cannot block the watch thread. The click is a POSTED
    `BM_CLICK`: a sent one would not return until the button's handler did,
    and Don't Send's handler opens the next modal dialog."""

    BM_CLICK = 0x00F5
    WM_GETTEXT = 0x000D
    SMTO_ABORTIFHUNG = 0x0002
    TEXT_TIMEOUT_MS = 2000
    PROCESS_TERMINATE = 0x0001
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    SYNCHRONIZE = 0x00100000

    def __init__(self):
        self._api = None

    def _load(self):
        if self._api is not None:
            return self._api
        from ctypes import wintypes
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        proc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND,
                                  wintypes.LPARAM)
        user32.EnumWindows.argtypes = (proc, wintypes.LPARAM)
        user32.EnumChildWindows.argtypes = (wintypes.HWND, proc,
                                            wintypes.LPARAM)
        user32.GetClassNameW.argtypes = (wintypes.HWND, wintypes.LPWSTR,
                                         ctypes.c_int)
        user32.GetWindowTextW.argtypes = (wintypes.HWND, wintypes.LPWSTR,
                                          ctypes.c_int)
        user32.GetWindowThreadProcessId.argtypes = (
            wintypes.HWND, ctypes.POINTER(wintypes.DWORD))
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        user32.IsWindowVisible.argtypes = (wintypes.HWND,)
        user32.SendMessageTimeoutW.argtypes = (
            wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
            wintypes.UINT, wintypes.UINT, ctypes.POINTER(ctypes.c_size_t))
        user32.SendMessageTimeoutW.restype = ctypes.c_ssize_t
        user32.PostMessageW.argtypes = (wintypes.HWND, wintypes.UINT,
                                        wintypes.WPARAM, wintypes.LPARAM)
        user32.IsWindow.argtypes = (wintypes.HWND,)
        kernel32.OpenProcess.argtypes = (wintypes.DWORD, wintypes.BOOL,
                                         wintypes.DWORD)
        kernel32.OpenProcess.restype = wintypes.HANDLE
        kernel32.QueryFullProcessImageNameW.argtypes = (
            wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR,
            ctypes.POINTER(wintypes.DWORD))
        kernel32.WaitForSingleObject.argtypes = (wintypes.HANDLE,
                                                 wintypes.DWORD)
        kernel32.WaitForSingleObject.restype = wintypes.DWORD
        kernel32.TerminateProcess.argtypes = (wintypes.HANDLE,
                                              wintypes.UINT)
        kernel32.CloseHandle.argtypes = (wintypes.HANDLE,)
        kernel32.ProcessIdToSessionId.argtypes = (
            wintypes.DWORD, ctypes.POINTER(wintypes.DWORD))
        self._api = (user32, kernel32, proc, wintypes)
        return self._api

    def _enumerate(self, child_of=None):
        user32, _kernel32, proc, _wintypes = self._load()
        found = []

        def visit(hwnd, _lparam):
            found.append(hwnd)
            return True

        callback = proc(visit)
        if child_of is None:
            user32.EnumWindows(callback, 0)
        else:
            user32.EnumChildWindows(child_of, callback, 0)
        return found

    def _class_name(self, hwnd):
        user32 = self._load()[0]
        buffer = ctypes.create_unicode_buffer(256)
        user32.GetClassNameW(hwnd, buffer, len(buffer))
        return buffer.value

    def windows(self):
        try:
            user32, _kernel32, _proc, wintypes = self._load()
            title = ctypes.create_unicode_buffer(512)
            out = []
            for hwnd in self._enumerate():
                pid = wintypes.DWORD(0)
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                user32.GetWindowTextW(hwnd, title, len(title))
                out.append(Window(hwnd, self._class_name(hwnd), title.value,
                                  int(pid.value),
                                  bool(user32.IsWindowVisible(hwnd))))
            return out
        except Exception:
            return []

    def session_id(self, pid):
        """The Terminal Services session of `pid`, or None."""
        try:
            _user32, kernel32, _proc, wintypes = self._load()
            session = wintypes.DWORD(0)
            if not kernel32.ProcessIdToSessionId(int(pid),
                                                 ctypes.byref(session)):
                return None
            return int(session.value)
        except Exception:
            return None

    def csrss_pid(self):
        """The pid of this process's own session's csrss.exe, from
        `ntdll!CsrGetProcessId()` -- no handle and no right needed -- or
        None."""
        try:
            ntdll = ctypes.WinDLL("ntdll")
            ntdll.CsrGetProcessId.argtypes = ()
            ntdll.CsrGetProcessId.restype = ctypes.c_void_p
            pid = ntdll.CsrGetProcessId()
            return int(pid) if pid else None
        except Exception:
            return None

    def children(self, hwnd):
        """[(hwnd, class, caption or None, owning pid)] of `hwnd`'s
        descendants."""
        try:
            user32, _kernel32, _proc, wintypes = self._load()
            out = []
            for child in self._enumerate(child_of=hwnd):
                buffer = ctypes.create_unicode_buffer(256)
                result = ctypes.c_size_t(0)
                answered = user32.SendMessageTimeoutW(
                    child, self.WM_GETTEXT, len(buffer),
                    ctypes.addressof(buffer), self.SMTO_ABORTIFHUNG,
                    self.TEXT_TIMEOUT_MS, ctypes.byref(result))
                text = buffer.value if answered else None
                pid = wintypes.DWORD(0)
                user32.GetWindowThreadProcessId(child, ctypes.byref(pid))
                out.append((child, self._class_name(child), text,
                            int(pid.value)))
            return out
        except Exception:
            return []

    def click(self, hwnd):
        try:
            user32 = self._load()[0]
            return bool(user32.PostMessageW(hwnd, self.BM_CLICK, 0, 0))
        except Exception:
            return False

    def is_window(self, hwnd):
        """True while `hwnd` exists; True on any failure too, so a click is
        never reported as having closed a window it may not have."""
        try:
            user32 = self._load()[0]
            return bool(user32.IsWindow(hwnd))
        except Exception:
            return True

    def open_process(self, pid, terminate=True):
        """A handle on `pid`. `terminate=False` never even asks for the
        right to end it."""
        try:
            _user32, kernel32, _proc, _wintypes = self._load()
            base = self.PROCESS_QUERY_LIMITED_INFORMATION | self.SYNCHRONIZE
            if terminate:
                handle = kernel32.OpenProcess(
                    base | self.PROCESS_TERMINATE, False, int(pid))
                if handle:
                    return _Win32Process(kernel32, handle, True)
            handle = kernel32.OpenProcess(base, False, int(pid))
            if handle:
                return _Win32Process(kernel32, handle, False)
            return None
        except Exception:
            return None


def default_desktop():
    """The desktop the recovery acts on when none was injected. The suite
    replaces this function for the whole module (no test may ever reach a
    real window or process)."""
    if sys.platform != "win32":
        return NullDesktop()
    return Win32Desktop()


class CrashRecovery:
    """One automatic recovery from QuickBooks' crash dialog.

    `run(key, answered)` returns True when it clicked Don't Send (and then
    did whatever else was needed), False when it touched nothing -- the
    caller then prints the crash line and the operator acts by hand. Each step
    has exactly one candidate or none:

      1. exactly one visible top-level window of class `#32770` titled
         exactly `CRASH_DIALOG_TITLE`, owned by a process whose image is
         `QBW.EXE` (checked through the process handle that is kept for the
         kill, so the pid cannot be reused under it);
      2. exactly one child of class `Button` whose caption, `&` removed, is
         exactly `Don't Send` -- `&Send` can never match;
      3. within `ack` seconds, two measured follow-ups, each acknowledged
         when it is the ONE candidate with ONE button: Windows' terminate
         box (`#32770`, title `[<window title>: ]QBW.EXE - ...`, owned by
         this session's csrss.exe) and QuickBooks' own `MauuiMessage`
         "QuickBooks Desktop Information" of the crash dialog's process with
         one `MauiPushButton` "OK". Windows shows terminate boxes one at a
         time, so one an earlier crash left on screen holds this crash's
         back: such boxes are answered one after another as Windows shows
         them (each clicked once, none after one that stayed, at most
         `AUTO_RECOVER_MAX_BOXES`) until this crash's own is answered or
         none follows; QuickBooks' message is clicked once;
      4. if within `exit_wait` seconds of the click the process has not
         exited and the request in flight has not answered (`answered()`:
         the main thread's call returned), that process is ended.

    Bounds, poll and clock are seams so a suite never sleeps for real.
    """

    def __init__(self, desktop, printer, root=None, clock=None, sleep=None,
                 ack=None, exit_wait=None, kill_wait=None, poll=None,
                 stopped=None, verify=None):
        self.desktop = desktop
        self.printer = printer
        self.root = root
        self._clock = clock or time.monotonic
        self._sleep = sleep or time.sleep
        self.ack = float(AUTO_RECOVER_ACK_SECONDS if ack is None else ack)
        self.exit_wait = float(AUTO_RECOVER_EXIT_SECONDS if exit_wait is None
                               else exit_wait)
        self.kill_wait = float(AUTO_RECOVER_KILL_SECONDS if kill_wait is None
                               else kill_wait)
        self.poll = float(AUTO_RECOVER_POLL_SECONDS if poll is None
                          else poll)
        self._stopped = stopped or (lambda: False)
        self.verify = float(AUTO_RECOVER_VERIFY_SECONDS if verify is None
                            else verify)

    def _closed(self, hwnd):
        """True once window `hwnd` is gone, looked for up to `verify`
        seconds: what a click is reported by (a posted click can be dropped
        while PostMessage still says it was sent)."""
        deadline = self._clock() + self.verify
        while True:
            if not self.desktop.is_window(hwnd):
                return True
            if self._clock() >= deadline or self._stopped():
                return False
            self._sleep(AUTO_RECOVER_VERIFY_POLL_SECONDS)

    @staticmethod
    def _is_crash_dialog(window):
        return (window.window_class == CRASH_DIALOG_CLASS
                and window.title == CRASH_DIALOG_TITLE and window.visible)

    def run(self, key=None, answered=None):
        answered = answered or (lambda: False)
        dialogs = [window for window in self.desktop.windows()
                   if self._is_crash_dialog(window)]
        if len(dialogs) != 1:
            return False
        dialog = dialogs[0]
        process = self.desktop.open_process(dialog.pid)
        if process is None:
            return False
        try:
            if not is_quickbooks_image(process.image()):
                return False
            buttons = [hwnd for hwnd, window_class, text, owner
                       in self.desktop.children(dialog.hwnd)
                       if window_class == BUTTON_CLASS
                       and owner == dialog.pid
                       and isinstance(text, str)
                       and text.replace("&", "") == DONT_SEND_CAPTION]
            if len(buttons) != 1:
                return False
            # What is on screen BEFORE the click cannot be the box the
            # click causes: a terminate box among it is an earlier crash's,
            # answered first because it holds this crash's box back.
            before = {window.hwnd for window in self.desktop.windows()}
            if not self.desktop.click(buttons[0]):
                return False
            self.printer.crash_recovery("dont_send", key=key, root=self.root)
            self._settle(dialog, process, answered, before)
        finally:
            process.close()
        return True

    def _is_session_csrss(self, pid, dialog=None):
        """`pid` is the csrss.exe of this process's own Windows session
        (`ntdll!CsrGetProcessId()`), and that session is the crash dialog's
        own (when one is given). csrss.exe is never opened: a non-elevated
        process may not (error 5). A session that CAN be read for `pid` must
        be ours as well."""
        csrss = self.desktop.csrss_pid()
        if csrss is None or pid != csrss:
            return False
        own = self.desktop.session_id(os.getpid())
        if own is None:
            return False
        if dialog is not None and self.desktop.session_id(dialog.pid) != own:
            return False
        owner = self.desktop.session_id(pid)
        return owner is None or owner == own

    def _terminate_boxes(self, exclude_pid=None, before=()):
        """Visible candidates for Windows' terminate box for QBW.EXE by
        class and title; the caller checks the owner."""
        return [window for window in self.desktop.windows()
                if window.visible
                and window.window_class == TERMINATE_BOX_CLASS
                and is_terminate_box_title(window.title)
                and window.pid != exclude_pid
                and window.hwnd not in before]

    def _session_boxes(self):
        """Windows' terminate boxes for QBW.EXE on screen now, owned by this
        session's csrss.exe."""
        return [window for window in self._terminate_boxes()
                if self._is_session_csrss(window.pid)]

    def _next_box(self):
        """The boxes on screen once Windows had up to
        `AUTO_RECOVER_NEXT_BOX_SECONDS` to show the next queued one (empty:
        none came)."""
        deadline = self._clock() + AUTO_RECOVER_NEXT_BOX_SECONDS
        while True:
            boxes = self._session_boxes()
            if boxes or self._clock() >= deadline or self._stopped():
                return boxes
            self._sleep(AUTO_RECOVER_VERIFY_POLL_SECONDS)

    def leftover(self, auto_recover):
        """At the end of a run: Windows' terminate boxes for QBW.EXE still
        on screen (the same title and owner checks as after Don't Send).
        Windows shows them one at a time -- closing one reveals the next
        queued one -- so with `auto_recover` the single OK is clicked while
        the box is the ONE such box with ONE button, each reported only once
        it closed, then the next is looked for, at most
        `AUTO_RECOVER_MAX_BOXES` in all. One line counts the boxes that
        closed; one line asks the operator to click OK when a box is still
        on screen (it did not close, it is not one to click, the cap was
        reached, or `auto_recover` is off). Returns "leftover" when a box is
        still on screen, "leftover_acknowledged" when all closed, or None
        when there was none."""
        boxes = self._session_boxes()
        if not boxes:
            return None
        closed = 0
        while (auto_recover and len(boxes) == 1
               and closed < AUTO_RECOVER_MAX_BOXES):
            button = self._single_button(boxes[0], BUTTON_CLASS)
            if not (button is not None and self.desktop.click(button)
                    and self._closed(boxes[0].hwnd)):
                break
            closed += 1
            # Also at the cap: whether one remains is known only once
            # Windows had the time to show the next queued box.
            boxes = self._next_box()
        if closed:
            self.printer.crash_recovery("leftover_acknowledged", count=closed)
        if boxes:
            self.printer.crash_recovery("leftover")
            return "leftover"
        return "leftover_acknowledged"

    def _single_button(self, window, button_class, caption=None):
        """The window's one control of `button_class` (with that caption,
        `&` removed, when one is named), or None. Any OTHER control of that
        class disqualifies the window: a dialog with two buttons is not one
        to answer."""
        buttons = [(hwnd, text, owner) for hwnd, window_class, text, owner
                   in self.desktop.children(window.hwnd)
                   if window_class == button_class]
        if len(buttons) != 1:
            return None
        hwnd, text, owner = buttons[0]
        if owner != window.pid:
            return None         # the button is the dialog's own
        if caption is not None and (not isinstance(text, str)
                                    or text.replace("&", "") != caption):
            return None
        return hwnd

    def _acknowledge_buttons(self, dialog, before=(), done=()):
        """{step: (button, window)} for the follow-ups present now, each the
        single candidate of its kind (two candidates of one kind: none of
        it). A terminate box that was already on screen before the click
        (`before`) is `acknowledged_earlier`: Windows shows these boxes one
        at a time, so while it stays, this crash's own box cannot appear. A
        box already clicked (`done`) is never a candidate again."""
        terminate = [window for window in self._terminate_boxes(
            dialog.pid, done) if window.hwnd != dialog.hwnd]
        message = [window for window in self.desktop.windows()
                   if window.visible and window.hwnd != dialog.hwnd
                   and window.window_class == QB_MESSAGE_CLASS
                   and window.title == QB_MESSAGE_TITLE
                   and window.pid == dialog.pid]
        out = {}
        if len(terminate) == 1 and self._is_session_csrss(
                terminate[0].pid, dialog):
            button = self._single_button(terminate[0], BUTTON_CLASS)
            if button is not None:
                step = ("acknowledged_earlier" if terminate[0].hwnd in before
                        else "acknowledged")
                out[step] = (button, terminate[0].hwnd)
        if len(message) == 1:
            button = self._single_button(message[0], QB_MESSAGE_BUTTON_CLASS,
                                         QB_MESSAGE_BUTTON_CAPTION)
            if button is not None:
                out["acknowledged_message"] = (button, message[0].hwnd)
        return out

    def _settle(self, dialog, process, answered, before=()):
        started = self._clock()
        acknowledged, clicked = set(), set()
        # Terminate boxes are answered one after another as Windows shows
        # them (queued: closing one reveals the next), each clicked once, at
        # most AUTO_RECOVER_MAX_BOXES; one that survives its click still
        # holds the queue, so no box is clicked after it.
        boxes, stuck = set(), False
        # Once an earlier crash's box was on screen (`blocked`), the boxes
        # Windows shows after it are earlier crashes' queued ones and, last,
        # this crash's own -- which one closed box was is known only
        # afterwards: a box followed by another was an earlier crash's, the
        # last is this crash's once QuickBooks exits. `unresolved`: a box
        # that closed and is not known yet; `last_close`: when one closed.
        blocked, unresolved, last_close = False, False, None

        def resolve(step):
            nonlocal unresolved
            if unresolved:
                unresolved = False
                self.printer.crash_recovery(step)

        while not self._stopped():
            if process.wait(0):
                resolve("acknowledged")
                return              # QuickBooks exited by itself
            elapsed = self._clock() - started
            if elapsed <= self.ack:
                for step, (button, window) in sorted(
                        self._acknowledge_buttons(dialog, before,
                                                  boxes).items()):
                    box = step != "acknowledged_message"
                    if box and (stuck
                                or len(boxes) >= AUTO_RECOVER_MAX_BOXES):
                        continue
                    if not box and step in clicked:
                        continue    # QuickBooks' message: once, no retry
                    if not self.desktop.click(button):
                        continue
                    clicked.add(step)
                    if box:
                        boxes.add(window)
                    # Reported only once the window is gone.
                    if self._closed(window):
                        if box:
                            last_close = self._clock()
                            resolve("acknowledged_earlier")
                            if step == "acknowledged_earlier":
                                blocked = True
                            elif blocked:
                                unresolved = True
                                continue
                        acknowledged.add(step)
                        self.printer.crash_recovery(step)
                    elif box:
                        stuck = True
                        self.printer.crash_recovery("ack_unverified")
            # While an earlier crash's box held the queue, this crash's own
            # is waited for: a box closed less than
            # AUTO_RECOVER_NEXT_BOX_SECONDS ago may be followed by the next.
            done = (acknowledged or unresolved) and (
                not blocked or "acknowledged" in acknowledged or stuck
                or self._clock() - last_close
                >= AUTO_RECOVER_NEXT_BOX_SECONDS)
            if answered() and (done or elapsed >= self.ack):
                resolve("acknowledged_queued")
                return              # the blocked call came back
            if elapsed >= self.exit_wait:
                break
            self._sleep(self.poll)
        resolve("acknowledged_queued")
        if self._stopped():
            return
        if process.terminate() and process.wait(self.kill_wait):
            self.printer.crash_recovery("terminated", pid=dialog.pid,
                                        seconds=self.exit_wait)
        else:
            self.printer.crash_recovery("not_terminated", pid=dialog.pid,
                                        seconds=self.exit_wait,
                                        root=self.root)


class StallWatch:
    """"No progress for N seconds while a request is in flight" -- said WHILE
    the call is still blocked.

    **Why a thread, and why nothing but a printing one.** The failure this
    exists for is a `ProcessRequest` that never returns: QuickBooks sits on
    its "Unrecoverable Error" dialog and the main thread sits inside
    `Session.send`. Every check the main thread can make happens before that
    call or after it returns, so a watch that lived only on the main loop
    printed its line after a human had already dismissed the dialog -- i.e.
    after the operator already knew (a hung call can show zero CPU movement
    and no output for 15+ minutes). So a
    daemon thread wakes every `poll` seconds and prints. It touches NOTHING
    but this object's own four fields, under `_lock`, and the printer: no
    COM, no session, no store, no manifest. It cannot interfere with the
    single-threaded COM usage because it never calls into COM, and it is not
    a second process. It is a daemon, so it never keeps the process alive,
    and `stop()` joins it before the run's summary is printed.

    **What counts as silence.** The clock starts when a request goes
    out (`start()`) and restarts on every page that arrives (`beat()`), and
    `done()` clears the key. With no key in flight nothing is printed, so the
    host query before the first slice, the bookkeeping between two slices,
    the phase boundaries and the attachment walk can never be blamed on a
    slice. Only time spent waiting on QuickBooks for a named request counts.

    **What it prints, and when.** The first `!! STALL` line appears within
    one `poll` of the silence crossing `seconds` -- 30 s after the 900 s
    default, i.e. at minute ~15.5 of a hang -- names the request in flight,
    the silence so far and the recovery, and repeats every `seconds` for as
    long as the call stays blocked, so it is still on screen hours later.
    `done()` checks once more before it restarts the clock, which catches
    the one case the thread can miss: a request that crossed the threshold
    and returned inside the same poll window.
    """

    THREAD_NAME = "qb-stall-watch"

    def __init__(self, printer, seconds=DEFAULT_STALL_SECONDS, root=None,
                 clock=None, poll=None, crash_probe=None, crash_record=None,
                 auto_recover=False, desktop=None, recovery=None):
        self.printer = printer
        self.seconds = float(seconds or 0)
        self.root = root
        # How often the thread looks. A tenth of the threshold, capped at
        # STALL_POLL_SECONDS: 30 s at the 900 s default, 6 s at the 60 s
        # floor, so the first line is never more than ~3% late.
        self.poll = (float(poll) if poll is not None else
                     min(STALL_POLL_SECONDS, max(self.seconds / 10.0, 0.01)))
        self._clock = clock or time.monotonic
        self._lock = threading.Lock()
        self._since = None
        self._warned = None
        self._key = None
        self._stop = threading.Event()
        self._thread = None
        # True while QuickBooks' crash dialog is on screen. The default reads
        # the desktop through `crash_dialog_open` (Windows only; elsewhere and
        # on any failure it answers False, i.e. the plain stall line stays
        # the only signal); tests inject their own.
        if crash_probe is None:
            crash_probe = (functools.partial(crash_dialog_open, desktop)
                           if desktop is not None else crash_dialog_open)
        self._crash_probe = crash_probe
        self._crash_warned = None
        # The FIRST sighting of the crash dialog since the main thread last
        # asked (`take_crash`), as the one-element tuple `(key in flight,)`
        # -- the key is None when QuickBooks died between requests. A fact
        # the thread records and the main thread reads; the thread still
        # decides nothing.
        self._crash_seen = None
        # Called ONCE per sighting with the key in flight, so the fact
        # "QuickBooks crashed while THIS request was out" survives the kill
        # that the blocked call otherwise needs (`IN_FLIGHT_NAME`). It is the
        # one thing the thread does besides printing, and it is the one
        # moment the fact exists: the main thread is inside the call.
        self._crash_record = crash_record
        # On a sighting, click Don't Send and unblock the call
        # (`CrashRecovery`) instead of only printing. Off by default here;
        # the run passes `--no-auto-recover`'s inverse. `desktop` is what the
        # recovery acts on (None: `default_desktop()` at the moment it is
        # needed), `recovery` a test seam for the whole step.
        self.auto_recover = bool(auto_recover)
        self._desktop = desktop
        self._recovery = recovery
        # The end-of-run look for a terminate box is due only after THIS
        # run's crash: with auto-recover one whose dialog passed the QBW.EXE
        # full-path check (the recovery clicked Don't Send); without it, a
        # sighting of the crash dialog (the line only, nothing clicked).
        self._sweep_due = False
        # Moved by every start() and done(): "the request in flight has
        # answered" is "the generation is no longer the one at the sighting".
        self._generation = 0
        # Set while no recovery is running; the main thread's reopen waits
        # for it, so it never relaunches QuickBooks under a process that is
        # still being ended.
        self._idle = threading.Event()
        self._idle.set()
        # Extra silence allowed while the main thread reopens the session:
        # BeginSession that starts QuickBooks in unattended mode can take
        # over two minutes. An allowance, not a pause: a
        # reopen that hangs for good is still reported.
        self._allowance = 0.0

    # -- the main thread's side ------------------------------------------
    def start(self, key):
        """A request is about to go out: name it and start the clock."""
        with self._lock:
            self._key = key
            self._since = self._clock()
            self._warned = None
            self._generation += 1

    def beat(self):
        """A page of the request in flight arrived: that is progress, so the
        silence starts again. The key stays -- the slice is not done.

        It checks FIRST, for `done()`'s reason: a page that itself took longer
        than the threshold and arrived inside one poll window would otherwise
        be the one silence nobody reports (with the check after the reset, a
        single slow page would print nothing at all)."""
        fired = self.tick()
        with self._lock:
            if self._key is not None:
                self._since = self._clock()
                self._warned = None
        return fired

    def done(self):
        """The request is over, however it ended. Check once more first -- a
        request that crossed the threshold and returned inside one poll
        window would otherwise go unreported -- then clear the key, which is
        what silences the thread until the next `start()`. The key is cleared
        in a `finally`, so not even a failing print can leave it set."""
        try:
            return self.tick()
        finally:
            with self._lock:
                self._key = None
                self._since = None
                self._warned = None
                self._generation += 1

    def returned(self):
        """The call in flight came back to the main thread -- an answer or
        an error. Moves the generation, which is what the recovery's
        `answered()` reads, and nothing else: the key and the stall clock
        stay until `done()`."""
        with self._lock:
            self._generation += 1

    @contextlib.contextmanager
    def reopening(self):
        """`with watch.reopening():` around a session reopen.

        Waits (bounded) for a recovery still in progress -- the process it
        is ending must be gone before the SDK is asked to start QuickBooks
        again -- then raises the stall threshold by
        `REOPEN_LAUNCH_ALLOWANCE_SECONDS`: an unattended BeginSession spends
        minutes starting QuickBooks, which is the reopen working, while one
        that never returns must still be named. On exit the silence starts
        again at the normal threshold.

        A reopen is only ever started by the main thread AFTER the call in
        flight came back, so that call has ANSWERED, however it ended -- and
        the recovery must know before it waits here: `answered()` moves only
        on `start()` / `done()`, which on an error return come after this
        reopen, so a QuickBooks that came back after Don't Send (the call
        returned, the file still open) would be ended at
        `AUTO_RECOVER_EXIT_SECONDS` anyway."""
        self.returned()
        self._idle.wait(timeout=AUTO_RECOVER_ACK_SECONDS
                        + AUTO_RECOVER_EXIT_SECONDS
                        + AUTO_RECOVER_KILL_SECONDS + 10.0)
        with self._lock:
            self._allowance = REOPEN_LAUNCH_ALLOWANCE_SECONDS
            # The allowance is counted from the reopen's own start: the
            # dead request's silence and the recovery's wait
            # before it must not be charged to the launch.
            if self._key is not None:
                self._since = self._clock()
                self._warned = None
        try:
            yield
        finally:
            with self._lock:
                self._allowance = 0.0
                if self._key is not None:
                    self._since = self._clock()
                    self._warned = None

    @contextlib.contextmanager
    def request(self, key):
        """`with watch.request(key):` around one request and its retries.

        The only way the run names a request to the watch: the key is
        set on entry and cleared on EVERY exit -- a return, a parse error
        handed up for the version fallback, a refusal, a refused reopen,
        `ReportCapReached` from the cap. A key that outlived its request made
        whatever came next -- the attachment walk after a capped report phase
        -- read as a stalled request and told the operator to kill a healthy
        run. A failure to PRINT the closing check (a key the printer refuses)
        is swallowed here rather than allowed to replace the exception the
        request is already raising; the derived suite test makes that case
        impossible anyway.
        """
        self.start(key)
        try:
            yield
        finally:
            with contextlib.suppress(ValueError):
                self.done()

    # -- the check, shared by both threads ---------------------------------
    def tick(self):
        """Print the stall line when it is due. True when it printed."""
        if self.seconds <= 0:
            return False
        with self._lock:
            if self._key is None or self._since is None:
                return False
            now = self._clock()
            silent = now - self._since
            if silent < self.seconds + self._allowance:
                return False
            if self._warned is not None and now - self._warned < self.seconds:
                return False
            self._warned = now
            key = self._key
        self.printer.stall(key, silent, self.root)
        return True

    # -- the thread ----------------------------------------------------------
    def begin(self):
        """Start the watching thread (idempotent; nothing at `seconds` 0)."""
        if self.seconds <= 0 or self._thread is not None:
            return
        self._stop.clear()
        self._thread = threading.Thread(target=self._watch,
                                        name=self.THREAD_NAME, daemon=True)
        self._thread.start()

    def stop(self):
        """Stop the thread and wait for it, so no line can follow the run's
        own summary. Idempotent, and safe when the thread never started."""
        self._stop.set()
        thread, self._thread = self._thread, None
        if thread is not None:
            thread.join(timeout=max(self.poll * 4, 1.0))
        with self._lock:
            self._key = None
            self._since = None

    def crash_check(self):
        """Print the crash line when QuickBooks' crash dialog is on screen.

        Independent of the stall threshold, because the dialog IS the answer
        the threshold only infers: "has crashed" within one poll instead of
        "may have crashed" at minute ~15.5. Rate-limited like the stall line
        (once per `seconds`). The PROBE is read-only: it only enumerates
        top-level windows and compares two strings, and nothing it reads is
        printed or kept. With `auto_recover` (the default of a run) a
        sighting then hands over to `CrashRecovery` -- Don't Send, the two
        measured follow-ups, ending a stuck QBW.EXE -- and only when that
        touched nothing is the crash line printed for a human. The main
        thread's control flow is unchanged either way: what follows is the
        blocked call returning. True when it printed or recovered.
        """
        probe = self._crash_probe
        if probe is None:
            return False
        if not probe():
            return False
        now = self._clock()
        first = None
        with self._lock:
            if not self.auto_recover:
                self._sweep_due = True
            if self._crash_seen is None:
                self._crash_seen = (self._key,)
                first = self._key
            due = (self._crash_warned is None
                   or now - self._crash_warned >= self.seconds)
            key = self._key
        # The record and the recovery are never rate-limited: the
        # re-asked, smaller slice can crash QuickBooks again within
        # `seconds` of the first crash, and that one must be recovered and
        # recorded too. Only the printed crash line is limited.
        if first is not None and self._crash_record is not None:
            with contextlib.suppress(Exception):
                self._crash_record(first)
        if self.auto_recover and self._recover(key):
            return True
        if not due:
            return False
        with self._lock:
            self._crash_warned = now
        self.printer.crashed(key, self.root)
        return True

    def _recover(self, key):
        """Don't Send, acknowledge, end a QuickBooks that stays stuck
        (`CrashRecovery`). True when it clicked Don't Send; False when it
        touched nothing, and the caller prints the crash line for a human."""
        with self._lock:
            generation = self._generation

        def answered():
            if key is None:
                return False        # nothing in flight to answer
            with self._lock:
                return self._generation != generation

        self._idle.clear()
        try:
            recovery = self._recovery
            if recovery is None:
                recovery = CrashRecovery(
                    self._desktop if self._desktop is not None
                    else default_desktop(),
                    self.printer, root=self.root, stopped=self._stop.is_set)
            recovered = bool(recovery.run(key, answered))
            if recovered:
                with self._lock:
                    self._sweep_due = True
            return recovered
        except Exception:
            return False
        finally:
            self._idle.set()

    def leftover_terminate_box(self):
        """End of the run: Windows' terminate box for QBW.EXE still on screen
        is clicked (auto-recover) or named in one line (`--no-auto-recover`).
        Only after this run's crash (`_sweep_due`); see
        `CrashRecovery.leftover`. Never raises."""
        with self._lock:
            if not self._sweep_due:
                return None
        try:
            desktop = (self._desktop if self._desktop is not None
                       else default_desktop())
            return CrashRecovery(desktop, self.printer,
                                 root=self.root).leftover(self.auto_recover)
        except Exception:
            return None

    def take_crash(self):
        """(seen, key): whether the crash dialog was seen since the last call,
        and which request was in flight at the first sighting (None: none
        was). Reading it clears it, so a sighting belongs to exactly one
        failure.

        This is the evidence `Extractor._planned_attempts` reads to tell a
        session that was ALREADY dead (QuickBooks crashed while nothing was
        in flight, so the request that then failed never ran) from one that
        died DURING the request. No sighting -- another locale's dialog
        title, `--stall-seconds 0`, a death with no dialog -- is not
        evidence of either, and the caller takes the safe side: smaller.
        """
        with self._lock:
            seen, self._crash_seen = self._crash_seen, None
        return (seen is not None, seen[0] if seen is not None else None)

    def _watch(self):
        while not self._stop.wait(self.poll):
            try:
                self.tick()
                self.crash_check()
            except Exception:       # never let the watcher take the run down
                pass


# ---------------------------------------------------------------------------
# Where the extract may live: never inside this repository
# ---------------------------------------------------------------------------

def _frozen():
    """True inside a PyInstaller (or similar) build: there is no source
    checkout to protect, and no git tree around the bundled modules."""
    return bool(getattr(sys, "frozen", False))


def _git_toplevel():
    if _frozen():
        return None
    try:
        out = subprocess.run(
            ["git", "rev-parse", "--show-toplevel"], cwd=HERE,
            capture_output=True, text=True, timeout=20, check=False)
    except (OSError, subprocess.SubprocessError):
        return None
    path = out.stdout.strip()
    return path or None


def repo_roots():
    """Every directory that counts as "this repository".

    Two independent sources, so a missing or broken git does not disable the
    check: what git reports, and every parent of this file that holds a .git.
    A frozen build has no working tree of its own, so it has none; an
    installed package outside any git tree finds none either way.
    """
    if _frozen():
        return []
    roots = []
    top = _git_toplevel()
    if top:
        roots.append(top)
    directory = HERE
    while True:
        if os.path.exists(os.path.join(directory, ".git")):
            roots.append(directory)
        parent = os.path.dirname(directory)
        if parent == directory:
            break
        directory = parent
    seen, out = set(), []
    for root in roots:
        key = os.path.normcase(os.path.abspath(root))
        if key not in seen:
            seen.add(key)
            out.append(key)
    return out


def is_inside(path, parent):
    path = resolve_path(path)
    parent = resolve_path(parent)
    if path == parent:
        return True
    return path.startswith(parent.rstrip("\\/") + os.sep)


def root_inside_repo(root):
    """The repository root the extract root sits in, or None."""
    for repo in repo_roots():
        if is_inside(root, repo):
            return repo
    return None


# Windows allows none of these in a directory name, so a root containing one
# can never be created.
_FORBIDDEN_PATH_CHARS = set('<>:"|?*')


def unusable_root(root):
    """Why this root could never be created, or None.

    Checked before the session is opened, because opening one is not free:
    it starts a session on the live company file. A mistyped
    --out has to fail here rather than after the connection.
    """
    path = os.path.abspath(root)
    drive, rest = os.path.splitdrive(path)
    if sys.platform == "win32":
        for part in rest.split(os.sep):
            if set(part) & _FORBIDDEN_PATH_CHARS:
                return ('%s cannot be created: Windows allows none of <>:"|?* '
                        "in a directory name" % root)
    if drive and _LOCAL_DRIVE_RE.match(drive) and not os.path.isdir(drive + os.sep):
        return "%s cannot be created: drive %s does not exist" % (root, drive)
    return None


# The extract root holds the UNMASKED response text and records (SSN
# and card fields included), and a folder created under `C:\` inherits that
# drive's ACL, which on a default Windows install lets every local account
# read it. So the root a fresh run uses is owner-only: the account running
# the tool, SYSTEM and the Administrators group, inheritance off (so nothing
# the parent grants leaks in) and the ACEs themselves inheritable (so every
# file and folder the run creates under it carries the same list). SYSTEM and
# Administrators stay because backup and the operator's own elevated shell
# need them; they are the accounts that could take the folder anyway.
#
# The leaf is CREATED with that descriptor attached (CreateDirectory with
# SECURITY_ATTRIBUTES), so there is no window between "directory exists" and
# "DACL set" in which another local account can plant a subfolder. The
# same call is how a pre-existing leaf is detected without a race: it fails
# with ERROR_ALREADY_EXISTS. A pre-existing leaf on a FRESH run (not
# --resume/--reports-only, whose roots are somebody's decision and are never
# touched) is another account's pre-made folder or an operator's own: if the
# current user (or SYSTEM/Administrators) OWNS it AND it is EMPTY, the
# owner-only DACL is applied to it, exactly as to a new one; if anyone else
# owns it (or its owner cannot be read), or it already holds anything, the
# run is REFUSED (exit 5) and nothing is changed: an owner can always
# re-grant itself access, so whoever made the folder could read the extract,
# and on a populated folder the new DACL would reach everything already in it
# while a child another account planted keeps its own access. `main` asks
# the same question (`existing_root_problem`) before the session is opened,
# and `create_root` asks it again at the moment the leaf is found to exist.
# Failing to APPLY the DACL (no pywin32, a filesystem without ACLs) is still
# one `note:` line, never a refusal.
OWNER_ONLY_SIDS = ("S-1-5-18", "S-1-5-32-544")   # SYSTEM, Administrators
ERROR_ALREADY_EXISTS = 183


def _owner_only_sids():
    """[current user, SYSTEM, Administrators] as PySIDs (pywin32, lazily)."""
    import win32api
    import win32security
    token = win32security.OpenProcessToken(
        win32api.GetCurrentProcess(), win32security.TOKEN_QUERY)
    user = win32security.GetTokenInformation(token, win32security.TokenUser)[0]
    return [user] + [win32security.ConvertStringSidToSid(text)
                     for text in OWNER_ONLY_SIDS]


def _owner_only_dacl():
    import ntsecuritycon
    import win32security
    dacl = win32security.ACL()
    inherit = (ntsecuritycon.OBJECT_INHERIT_ACE
               | ntsecuritycon.CONTAINER_INHERIT_ACE)
    for sid in _owner_only_sids():
        dacl.AddAccessAllowedAceEx(win32security.ACL_REVISION, inherit,
                                   ntsecuritycon.FILE_ALL_ACCESS, sid)
    return dacl


def create_owner_only_dir(path):
    """Create the directory `path` (its parent must exist) with the
    owner-only DACL attached from the first instant. Raises FileExistsError
    when it already exists, anything else on any failure (ImportError without
    pywin32, a non-Windows host)."""
    import pywintypes
    import win32file
    import win32security
    descriptor = win32security.SECURITY_DESCRIPTOR()
    descriptor.SetSecurityDescriptorDacl(1, _owner_only_dacl(), 0)
    descriptor.SetSecurityDescriptorControl(
        win32security.SE_DACL_PROTECTED, win32security.SE_DACL_PROTECTED)
    attributes = win32security.SECURITY_ATTRIBUTES()
    attributes.SECURITY_DESCRIPTOR = descriptor
    try:
        win32file.CreateDirectory(path, attributes)
    except pywintypes.error as exc:
        if exc.winerror == ERROR_ALREADY_EXISTS:
            raise FileExistsError(path) from None
        raise


def set_owner_only_dacl(path):
    """Replace `path`'s DACL with the owner-only list. Raises on any failure
    (ImportError when pywin32 is not installed, `pywintypes.error`, a
    non-Windows host); `restrict_to_owner` is what turns that into a note.
    pywin32 is imported here and nowhere at module level, like the COM layer.
    """
    import win32security
    win32security.SetNamedSecurityInfo(
        path, win32security.SE_FILE_OBJECT,
        win32security.DACL_SECURITY_INFORMATION
        | win32security.PROTECTED_DACL_SECURITY_INFORMATION,
        None, None, _owner_only_dacl(), None)


def owned_by_current_user(path):
    """True when `path`'s owner is the current user, SYSTEM or the
    Administrators group (an elevated process creates objects owned by the
    group). Raises when the owner cannot be read."""
    import win32security
    descriptor = win32security.GetNamedSecurityInfo(
        path, win32security.SE_FILE_OBJECT,
        win32security.OWNER_SECURITY_INFORMATION)
    owner = descriptor.GetSecurityDescriptorOwner()
    return any(owner == sid for sid in _owner_only_sids())


def restrict_to_owner(path, setter=None):
    """None when `path` now carries the owner-only DACL, else ONE `note:`
    line. Never raises and never fails a run: a hardening that cannot be
    applied (no pywin32, a filesystem without ACLs) is reported and the run
    goes on, because an extraction that stops here has read nothing yet and
    the operator can still restrict the folder by hand. The note carries the
    exception's type only (a pywin32 error text can quote the path)."""
    try:
        (setter or set_owner_only_dacl)(path)
    except Exception as exc:  # noqa: BLE001 -- any failure is a note
        return ("note: could not restrict %s to its owner (%s); it keeps the "
                "permissions it inherited, so restrict it by hand"
                % (path, type(exc).__name__))
    return None


FRESH_ROOT_ADVICE = ("choose a new or empty folder; LedgerFerry creates it "
                     "readable only by you")


class RootRefused(Exception):
    """A fresh run's root already exists and cannot be used (exit 5). The
    message is the one line `main` prints."""


def is_reparse_point(path):
    """True when `path` itself (not what it points to) is a symbolic link,
    a junction or any other reparse point. An unreadable `lstat` counts as
    one (fail closed)."""
    try:
        if os.path.islink(path) or os.path.isjunction(path):
            return True
        attributes = getattr(os.lstat(path), "st_file_attributes", 0)
    except OSError:
        return True
    return bool(attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT)


def _reparse_refusal(root):
    return ("%s is a link or junction to another folder: %s"
            % (root, FRESH_ROOT_ADVICE))


def existing_root_problem(root, owner_check=None):
    """Why `root` cannot be a FRESH run's root because of what is already
    there, or None: it does not exist, or it is an EMPTY folder owned by
    this account (or SYSTEM/Administrators). Anything else -- a link or
    junction (every later call would follow it, and the owner-only DACL
    would land on its target), a file, a folder with anything in it (an
    unreadable listing counts), a folder another account owns or whose owner
    cannot be read -- is one line that ends in `FRESH_ROOT_ADVICE`."""
    if not os.path.lexists(root):
        return None
    if is_reparse_point(root):
        return _reparse_refusal(root)
    if not os.path.isdir(root):
        return "%s exists and is not a folder: %s" % (root, FRESH_ROOT_ADVICE)
    try:
        empty = not os.listdir(root)
    except OSError:
        empty = False
    if not empty:
        return ("%s already exists and is not empty: %s"
                % (root, FRESH_ROOT_ADVICE))
    try:
        ours = (owner_check or owned_by_current_user)(root)
    except Exception:  # noqa: BLE001 -- unreadable owner: not ours
        ours = False
    if not ours:
        return ("%s already exists and is not owned by this account (or its "
                "owner could not be read): %s" % (root, FRESH_ROOT_ADVICE))
    return None


def create_root(root, creator=None, setter=None, owner_check=None):
    """Create the extract root of a FRESH run; None, or ONE `note:` line.

    The parents are made normally (they are the operator's folders); the leaf
    is created with the owner-only descriptor attached. A leaf that already
    exists gets the same owner-only DACL when it is an empty folder we own,
    and raises `RootRefused` otherwise (see the comment above
    `OWNER_ONLY_SIDS`). When the owner-only creation itself fails (no
    pywin32, no ACL support) the leaf is made plainly and a note says it was
    not restricted. The only other exception is the OSError of the plain
    `os.makedirs`, which `main` reports as it always did.
    """
    os.makedirs(os.path.dirname(os.path.abspath(root)), exist_ok=True)
    try:
        (creator or create_owner_only_dir)(root)
        return None
    except FileExistsError:
        if os.path.lexists(root) and is_reparse_point(root):
            raise RootRefused(_reparse_refusal(root)) from None
        if not os.path.isdir(root):
            raise   # a FILE of that name: the OSError `main` always reported
    except Exception as exc:  # noqa: BLE001 -- any failure is a note
        if os.path.lexists(root) and is_reparse_point(root):
            raise RootRefused(_reparse_refusal(root)) from None
        os.makedirs(root, exist_ok=True)
        return ("note: could not create %s with an owner-only ACL (%s); it "
                "keeps the permissions it inherited, so restrict it by hand"
                % (root, type(exc).__name__))
    problem = existing_root_problem(root, owner_check)
    if problem:
        raise RootRefused(problem)
    note = restrict_to_owner(root, setter)
    # Something put into the folder between the emptiness check and the new
    # DACL keeps its own access whatever the folder now says: list it again.
    try:
        still_empty = not os.listdir(root)
    except OSError:
        still_empty = False
    if not still_empty:
        raise RootRefused("%s was no longer empty once it was restricted: %s"
                          % (root, FRESH_ROOT_ADVICE))
    return note


def company_folder(company_file):
    """The directory of the open company file, or None when QuickBooks did
    not report a path this tool can reason about.

    Three shapes are "unknown", and all of them for the same reason: that
    `os.path.abspath` would resolve them against this process's working
    directory, so the guard below would compare the extract root against a
    folder QuickBooks never named. An empty or whitespace-only name
    (`abspath("")` is the working directory itself), a bare file name with
    no directory in it, and any path that is not absolute -- with
    the working directory set to the repository, `"C:sample.QBW"` (a
    drive-relative path) resolves to the repository itself and
    `"Company Files\\sample.QBW"` resolves under it.

    So this returns an absolute directory or None, and `abspath`'s
    dependence on the working directory is out of the guard entirely.
    Nothing in the threat model controls what GetCurrentCompanyFileName
    returns, and a relative answer is not documented SDK behaviour; this is
    hardening that makes the promise unconditional.
    """
    text = str(company_file or "").strip()
    if not text or not os.path.dirname(text) or not os.path.isabs(text):
        return None
    return os.path.dirname(os.path.abspath(text)) or None


def refuse_root(root, company_file=None, check_company=False):
    """Why this extract root must not be used, or None.

    Four refusals, all of them exit 5: a path form the comparison cannot
    follow, a root inside this repository (`raw/` holds the unmasked
    response text, so a `git add -A` anywhere in the tree would ship company
    data to the remote), a root inside the company file's own directory
    (nothing of ours may be created next to the live company file), and --
    with `check_company` -- a company path QuickBooks did not report
    usably.

    The company check is skipped only before the session exists. Once the
    caller asks for it, an unknown company path is a refusal and not a skip:
    the same rule the integrity pre-flight applies to an unreadable process
    list. `GetCurrentCompanyFileName` returning an empty string is the
    reachable case — a `_com` failure raises instead.

    Single-user assumption: the comparison is lexical after resolution, so a
    company file QuickBooks reports over UNC (`\\\\SERVER\\Data\\sample.QBW`,
    i.e. a multi-user install) while --out names the same directory by drive
    letter stays in a different namespace and does not match. The tool is
    meant to read a restored copy single-user; multi-user support is not
    part of it.
    """
    if not is_local_path(root):
        return ("%s is not a plain local path (X:\\...). A device path "
                "(\\\\?\\...), a UNC share (\\\\host\\share\\...) or a volume "
                "GUID path can name a directory inside this repository under "
                "another spelling, so it is refused outright. Pass --out with "
                "a plain local path, for example %s." % (root, DEFAULT_ROOT))
    repo = root_inside_repo(root)
    if repo:
        return ("the extract root is inside this repository (%s). Company "
                "data must never land in the working tree; pass --out with a "
                "path outside it, for example %s." % (repo, DEFAULT_ROOT))
    if check_company or company_file is not None:
        folder = company_folder(company_file)
        if folder is None:
            return ("QuickBooks did not report which company file is open, "
                    "so this tool cannot tell whether the extract root sits "
                    "next to it. Open the company file in QuickBooks and run "
                    "this again.")
        if is_inside(root, folder):
            return ("the extract root is inside the company file's own "
                    "directory. Nothing of ours may be created next to "
                    "the company file; pass --out with a path outside "
                    "it, for example %s." % DEFAULT_ROOT)
    return None


# ---------------------------------------------------------------------------
# Pre-flight: Windows integrity level of this process and of QuickBooks
# ---------------------------------------------------------------------------
#
# Evidence for why this runs before any COM call: with QuickBooks elevated
# and Python at medium integrity, OpenConnection2 cannot see the running
# instance, tries to start a second QuickBooks and fails with 0x80040408,
# leaving a stray instance and a modal dialog an unattended run cannot clear.

QB_PROCESS_RE = re.compile(r"^qbw(32)?\.exe\Z", re.IGNORECASE)
UNKNOWN_INTEGRITY = 0x7FFFFFFF  # a token we cannot read counts as higher
SNAPSHOT_ATTEMPTS = 5
SNAPSHOT_RETRY_WAIT = 0.2
ERROR_BAD_LENGTH = 24      # CreateToolhelp32Snapshot's documented retry case
ERROR_NO_MORE_FILES = 18   # the normal end of Process32NextW
TH32CS_SNAPPROCESS = 0x00000002
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
TOKEN_QUERY = 0x0008
TOKEN_INTEGRITY_LEVEL = 25
TOKEN_ELEVATION = 20
MAX_PATH = 260


class _ProcessEntry32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", ctypes.c_ulong),
        ("cntUsage", ctypes.c_ulong),
        ("th32ProcessID", ctypes.c_ulong),
        ("th32DefaultHeapID", ctypes.c_void_p),
        ("th32ModuleID", ctypes.c_ulong),
        ("cntThreads", ctypes.c_ulong),
        ("th32ParentProcessID", ctypes.c_ulong),
        ("pcPriClassBase", ctypes.c_long),
        ("dwFlags", ctypes.c_ulong),
        ("szExeFile", ctypes.c_wchar * MAX_PATH),
    ]


class _SidAndAttributes(ctypes.Structure):
    _fields_ = [("Sid", ctypes.c_void_p), ("Attributes", ctypes.c_ulong)]


class _TokenMandatoryLabel(ctypes.Structure):
    _fields_ = [("Label", _SidAndAttributes)]


_API = {}


def _api():
    """kernel32 and advapi32 with every prototype declared.

    Declaring them is not optional: ctypes defaults a return value to a
    32-bit int, which truncates a 64-bit HANDLE on 64-bit Python. With the
    default, OpenProcess and GetCurrentProcess hand back a broken handle,
    every token looks unreadable, and the pre-flight below reports a
    mismatch that is not real — which would stop the whole extraction.
    """
    if _API:
        return _API["kernel32"], _API["advapi32"]
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
    handle = ctypes.c_void_p
    dword = ctypes.c_ulong
    kernel32.GetCurrentProcess.restype = handle
    kernel32.GetCurrentProcess.argtypes = []
    kernel32.OpenProcess.restype = handle
    kernel32.OpenProcess.argtypes = [dword, ctypes.c_int, dword]
    kernel32.CloseHandle.restype = ctypes.c_int
    kernel32.CloseHandle.argtypes = [handle]
    kernel32.CreateToolhelp32Snapshot.restype = handle
    kernel32.CreateToolhelp32Snapshot.argtypes = [dword, dword]
    kernel32.Process32FirstW.restype = ctypes.c_int
    kernel32.Process32FirstW.argtypes = [
        handle, ctypes.POINTER(_ProcessEntry32W)]
    kernel32.Process32NextW.restype = ctypes.c_int
    kernel32.Process32NextW.argtypes = [
        handle, ctypes.POINTER(_ProcessEntry32W)]
    kernel32.SetThreadExecutionState.restype = dword
    kernel32.SetThreadExecutionState.argtypes = [dword]
    advapi32.OpenProcessToken.restype = ctypes.c_int
    advapi32.OpenProcessToken.argtypes = [
        handle, dword, ctypes.POINTER(handle)]
    advapi32.GetTokenInformation.restype = ctypes.c_int
    advapi32.GetTokenInformation.argtypes = [
        handle, ctypes.c_int, ctypes.c_void_p, dword, ctypes.POINTER(dword)]
    advapi32.GetSidSubAuthorityCount.restype = ctypes.POINTER(ctypes.c_ubyte)
    advapi32.GetSidSubAuthorityCount.argtypes = [ctypes.c_void_p]
    advapi32.GetSidSubAuthority.restype = ctypes.POINTER(dword)
    advapi32.GetSidSubAuthority.argtypes = [ctypes.c_void_p, dword]
    _API["kernel32"], _API["advapi32"] = kernel32, advapi32
    return kernel32, advapi32


INVALID_HANDLE = ctypes.c_void_p(-1).value


def _snapshot(kernel32):
    """A process snapshot handle. CreateToolhelp32Snapshot is documented to
    fail with ERROR_BAD_LENGTH while the process list changes under it and to
    need retrying, so a transient failure is retried before giving up."""
    for attempt in range(SNAPSHOT_ATTEMPTS):
        handle = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
        if handle not in (None, 0, INVALID_HANDLE):
            return handle
        error = ctypes.get_last_error()
        if error != ERROR_BAD_LENGTH or attempt + 1 == SNAPSHOT_ATTEMPTS:
            raise OSError("CreateToolhelp32Snapshot failed (error %d)" % error)
        time.sleep(SNAPSHOT_RETRY_WAIT)
    raise OSError("CreateToolhelp32Snapshot failed")


def _processes():
    """[(pid, exe name)] through CreateToolhelp32Snapshot.

    Raises OSError when the list could not be enumerated completely. It must
    never return a short list as if it were the truth: the caller decides
    whether QuickBooks is running by what is in here, and an empty list that
    actually means "could not look" would let the pre-flight pass in exactly
    the state it exists to refuse.
    """
    kernel32, _advapi32 = _api()
    snapshot = _snapshot(kernel32)
    entry = _ProcessEntry32W()
    entry.dwSize = ctypes.sizeof(_ProcessEntry32W)
    found = []
    try:
        ctypes.set_last_error(0)
        if not kernel32.Process32FirstW(snapshot, ctypes.byref(entry)):
            raise OSError("Process32FirstW failed (error %d)"
                          % ctypes.get_last_error())
        while True:
            found.append((int(entry.th32ProcessID), entry.szExeFile))
            ctypes.set_last_error(0)
            if kernel32.Process32NextW(snapshot, ctypes.byref(entry)):
                continue
            error = ctypes.get_last_error()
            if error != ERROR_NO_MORE_FILES:
                raise OSError("Process32NextW failed (error %d)" % error)
            break
    finally:
        kernel32.CloseHandle(snapshot)
    # A complete enumeration always contains this process. If it does not,
    # the snapshot is not something to reason about.
    if os.getpid() not in {pid for pid, _name in found}:
        raise OSError("the process list does not contain this process")
    return found


def _token_integrity(handle):
    """(integrity level, elevated) of an open process, or None."""
    kernel32, advapi32 = _api()
    token = ctypes.c_void_p()
    if not advapi32.OpenProcessToken(handle, TOKEN_QUERY, ctypes.byref(token)):
        return None
    try:
        size = ctypes.c_ulong(0)
        advapi32.GetTokenInformation(
            token, TOKEN_INTEGRITY_LEVEL, None, 0, ctypes.byref(size))
        if not size.value:
            return None
        buffer = ctypes.create_string_buffer(size.value)
        if not advapi32.GetTokenInformation(
                token, TOKEN_INTEGRITY_LEVEL, buffer, size.value,
                ctypes.byref(size)):
            return None
        label = ctypes.cast(
            buffer, ctypes.POINTER(_TokenMandatoryLabel)).contents
        count = advapi32.GetSidSubAuthorityCount(label.Label.Sid)
        if not count:
            return None
        level = int(advapi32.GetSidSubAuthority(
            label.Label.Sid, count.contents.value - 1).contents.value)
        elevated = None
        elevation = ctypes.c_ulong(0)
        returned = ctypes.c_ulong(0)
        if advapi32.GetTokenInformation(
                token, TOKEN_ELEVATION, ctypes.byref(elevation),
                ctypes.sizeof(elevation), ctypes.byref(returned)):
            elevated = bool(elevation.value)
        return level, elevated
    finally:
        kernel32.CloseHandle(token)


def _process_integrity(pid):
    kernel32, _advapi32 = _api()
    handle = kernel32.OpenProcess(
        PROCESS_QUERY_LIMITED_INFORMATION, 0, pid)
    if not handle:
        return None
    try:
        return _token_integrity(handle)
    finally:
        kernel32.CloseHandle(handle)


def integrity_probe():
    """{"own": …, "quickbooks": […], "enumerated": bool}.

    Every unknown is reported as an unknown, never as an absence:
      * a QuickBooks process whose token cannot be read counts as higher
        integrity (UNKNOWN_INTEGRITY);
      * a process list that could not be read sets "enumerated" False, which
        integrity_mismatch treats as a mismatch.
    An empty list with "enumerated" True is a real answer — QuickBooks is not
    running — and must stay a pass, because the SDK reports that case itself.
    """
    own = None
    with contextlib.suppress(Exception):
        own = _token_integrity(_api()[0].GetCurrentProcess())
    quickbooks = []
    enumerated = True
    try:
        processes = _processes()
    except Exception:
        processes, enumerated = [], False
    for pid, name in processes:
        if not QB_PROCESS_RE.match(name or ""):
            continue
        found = None
        with contextlib.suppress(Exception):
            found = _process_integrity(pid)
        quickbooks.append(found if found else (UNKNOWN_INTEGRITY, None))
    return {"own": own, "quickbooks": quickbooks, "enumerated": enumerated}


def _elevation_word(elevated):
    return {True: "elevated", False: "not elevated"}.get(elevated, "unknown")


def integrity_mismatch(probe):
    """A message naming the mismatch, or None when the levels agree.

    Counts, levels and elevation flags only — nothing about the company file.
    """
    own = probe.get("own")
    quickbooks = probe.get("quickbooks") or []
    if probe.get("enumerated") is not True:
        # Unknown, not empty: refuse rather than connect blind. Anything but
        # an explicit True counts as unknown, so a caller that cannot say
        # whether it looked cannot accidentally pass.
        return ("The list of running processes could not be read, so this "
                "tool cannot tell whether QuickBooks runs at the same "
                "Windows integrity level. Run it again; if it keeps "
                "failing, close QuickBooks, start it normally (no 'Run as "
                "administrator') and run this again.")
    if not quickbooks:
        return None
    if not own:
        return ("This process's Windows integrity level could not be read, "
                "so it cannot be compared with QuickBooks'. Start both "
                "normally (no 'Run as administrator') and run again.")
    own_level, own_elevated = own
    for level, elevated in quickbooks:
        if level == own_level and (elevated is None or elevated == own_elevated):
            continue
        return (
            "QuickBooks runs at Windows integrity level 0x%X (%s) while this "
            "tool runs at 0x%X (%s). The request processor cannot see a "
            "QuickBooks instance at a different level: it tries to start a "
            "second QuickBooks and fails with 0x80040408. QuickBooks must "
            "not be started 'as administrator' while this tool runs "
            "unelevated (or the reverse). Close QuickBooks and any stray "
            "instance, start it normally, then run this again."
            % (level, _elevation_word(elevated), own_level,
               _elevation_word(own_elevated)))
    return None


# ---------------------------------------------------------------------------
# Keep the machine awake for the whole run
# ---------------------------------------------------------------------------

ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001


@contextlib.contextmanager
def keep_awake():
    """Ask Windows not to sleep while the run lasts; always cleared, so a
    power setting changed under a long run cannot cut it short."""
    with contextlib.suppress(Exception):
        _api()[0].SetThreadExecutionState(
            ES_CONTINUOUS | ES_SYSTEM_REQUIRED)
    try:
        yield
    finally:
        with contextlib.suppress(Exception):
            _api()[0].SetThreadExecutionState(ES_CONTINUOUS)


# ---------------------------------------------------------------------------
# The extract directory
# ---------------------------------------------------------------------------

# A single path component: letters, digits, `_`, `.` and `-`, at most 80, and
# the FIRST character a letter or digit, so `.` and `..` (or any name that
# starts with a dot, dash or underscore) can never be one.
_SAFE_PART_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_.-]{0,79}\Z")


def _safe_part(value):
    if not _SAFE_PART_RE.match(str(value)):
        raise ValueError("unsafe path component")
    return str(value)


def sha256_of(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(COPY_CHUNK), b""):
            digest.update(chunk)
    return digest.hexdigest()


def write_json_atomic(path, payload):
    """Write JSON through a temp file and replace, so a kill mid-write cannot
    leave a torn file.

    `JSON_SEPARATORS` and not `indent=2`: `manifest.json` is rewritten after
    every record slice and every `REPORT_MANIFEST_EVERY` report slices, and on
    a large payload `indent=2` costs about 7.5x the time and 2.3x the bytes
    of compact output for every one of those writes (on a manifest-shaped
    payload: 0.061 s / 2.52 MB against 0.011 s / 1.53 MB). `indent=0`
    (newlines without the indentation, the obvious middle) saves almost
    nothing, so there is no readable middle to take.

    Nothing downstream reads the formatting: every reader of `manifest.json`
    and `checkpoint.json` goes through `json.load`
    (`Store.load_manifest`/`load_checkpoint`, `gen_child_validity.py`, the
    suite's own `read_json`), the recorded sha256s are of the RESPONSE bytes
    and never of these files, and neither file is hand-edited -- the manifest
    is validated against `MANIFEST_SCHEMA` before it is written and
    `load_checkpoint` cuts an edited one down to its own schema anyway.

    What it costs is reading one by eye mid-run, which an unattended run's
    partial manifest is genuinely used for: `py -3.12 -m json.tool
    <root>\\manifest.json` is the answer and the operator docs say so.
    """
    temp = path + ".tmp"
    with open(temp, "w", encoding="utf-8") as handle:
        json.dump(payload, handle, separators=JSON_SEPARATORS,
                  ensure_ascii=False)
        handle.write("\n")
        handle.flush()
        os.fsync(handle.fileno())
    os.replace(temp, path)


class PartWriter:
    """The NDJSON of one slice: written to a temp file, renamed into place
    when the slice is complete. A restarted slice therefore cannot leave
    duplicate or partial lines behind."""

    def __init__(self, final_path):
        self.final_path = final_path
        self.temp_path = final_path + ".tmp"
        os.makedirs(os.path.dirname(final_path), exist_ok=True)
        self._handle = open(self.temp_path, "w", encoding="utf-8")
        self.lines = 0

    def write(self, records):
        for record in records:
            self._handle.write(json.dumps(record, ensure_ascii=False) + "\n")
            self.lines += 1
        self._handle.flush()

    def commit(self):
        os.fsync(self._handle.fileno())
        self._handle.close()
        os.replace(self.temp_path, self.final_path)

    def discard(self):
        with contextlib.suppress(Exception):
            self._handle.close()
        with contextlib.suppress(OSError):
            os.remove(self.temp_path)


class Store:
    """Everything on disk under the extract root."""

    def __init__(self, root):
        self.root = os.path.abspath(root)

    # -- paths ----------------------------------------------------------
    @property
    def manifest_path(self):
        return os.path.join(self.root, "manifest.json")

    @property
    def checkpoint_path(self):
        return os.path.join(self.root, "checkpoint.json")

    def json_path(self, type_name):
        return os.path.join(self.root, "json", _safe_part(type_name) + ".ndjson")

    def part_path(self, type_name, label):
        return os.path.join(self.root, "json", "parts", _safe_part(type_name),
                            _safe_part(label) + ".ndjson")

    def raw_dir(self, type_name):
        return os.path.join(self.root, "raw", _safe_part(type_name))

    def raw_path(self, type_name, label, page):
        return os.path.join(self.raw_dir(type_name), "%s-page-%04d.xml.gz" % (
            _safe_part(label), int(page)))

    def attachments_dir(self):
        return os.path.join(self.root, "attachments")

    def report_path(self, name):
        return os.path.join(self.root, "reports", _safe_part(name) + ".json")

    def relative(self, path):
        return os.path.relpath(path, self.root).replace(os.sep, "/")

    def prepare(self):
        for part in ("raw", "json", os.path.join("json", "parts")):
            os.makedirs(os.path.join(self.root, part), exist_ok=True)

    # -- raw pages ------------------------------------------------------
    def clear_raw(self, type_name, label):
        """Drop the pages of a slice that is about to be (re)read, so a
        failed attempt cannot leave stale page files behind."""
        pattern = os.path.join(
            self.raw_dir(type_name), _safe_part(label) + "-page-*.xml.gz")
        for path in glob.glob(pattern):
            with contextlib.suppress(OSError):
                os.remove(path)

    def write_raw(self, type_name, label, page, text):
        """gzip of the exact response text, unmodified. mtime 0 keeps the file
        (and its sha256) reproducible for the same response.

        `RAW_GZIP_LEVEL` is stated rather than left to gzip's implicit 9: the
        measured curve is in the constant. The `sha256` returned below is of
        `payload` -- the response text -- and not of the container, so the
        level changes no digest anyone has recorded.
        """
        path = self.raw_path(type_name, label, page)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        payload = text.encode("utf-8", "surrogatepass")
        with open(path, "wb") as handle:
            with gzip.GzipFile(fileobj=handle, mode="wb", mtime=0,
                               compresslevel=RAW_GZIP_LEVEL) as gz:
                gz.write(payload)
            handle.flush()
            os.fsync(handle.fileno())
        return {"file": self.relative(path), "bytes": len(payload),
                "sha256": hashlib.sha256(payload).hexdigest()}

    # -- reports --------------------------------------------------------
    def write_report(self, name, payload):
        """reports/<Name>.json: the converted ReportRet, nothing added. The
        raw response of the same report is under raw/reports/.

        Compact, for the reason `write_json_atomic` states and with one extra
        fact of its own: the plan writes **one of these per slice**, thousands
        of them, and the raw response next to it is the evidence a human goes
        to anyway. The `sha256` returned here is of the bytes written, so a
        root written by this code and one written by an earlier version record
        different digests for the same response -- which is why the digest is
        recorded per slice rather than compared across runs, and why
        `raw`'s digest (taken over the response text, not the gzip) is the one
        that has to be stable.
        """
        path = self.report_path(name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        data = (json.dumps(payload, separators=JSON_SEPARATORS,
                           ensure_ascii=False) + "\n").encode("utf-8")
        temp = path + ".tmp"
        with open(temp, "wb") as handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temp, path)
        return {"file": self.relative(path), "bytes": len(data),
                "sha256": hashlib.sha256(data).hexdigest()}

    def clear_report(self, name):
        """Drop whatever a failed attempt at one report left behind.

        The report phase writes nothing until a response has arrived
        whole, so there is normally nothing to drop -- but a partially written
        slice must be discarded BEFORE its sub-slices are written, the
        way `concat()` discards a partial record slice, and the only honest
        way to promise that is to do it rather than to argue that it cannot
        happen.
        """
        for path in [self.report_path(name)] + glob.glob(os.path.join(
                self.raw_dir("reports"), _safe_part(name) + "-page-*.xml.gz")):
            with contextlib.suppress(OSError):
                os.remove(path)

    # -- the report sidecar: append-only, the authority on what is done --
    @property
    def report_sidecar_path(self):
        return os.path.join(self.root, REPORT_SIDECAR_NAME)

    # -- the cross-checks' findings: identifiers, so inside the root only --
    @property
    def crosscheck_path(self):
        return os.path.join(self.root, CROSSCHECK_FINDINGS_NAME)

    def write_crosscheck_findings(self, findings):
        """One JSON line per cross-check finding, inside the extract root.

        A `TxnID` and an account name are record content, so a failure says
        *how many* and *which slice* on stdout and in `manifest.json`, and the
        identifiers themselves are written here -- the only place they may be,
        and the file a human needs to find the one transaction QuickBooks
        knows about and we did not read. It is rewritten per run, because it
        describes this run's verdict and a stale line would read as a current
        finding.
        """
        path = self.crosscheck_path
        if not findings:
            with contextlib.suppress(OSError):
                os.remove(path)
            return None
        data = "".join(json.dumps({"finding": reason, "id": identifier},
                                  ensure_ascii=False) + "\n"
                       for reason, identifier in findings).encode("utf-8")
        temp = path + ".tmp"
        with open(temp, "wb") as handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temp, path)
        return {"file": self.relative(path), "lines": len(findings)}

    def ndjson_records(self, type_name):
        """Every record of one type, from json/<Type>.ndjson or its parts.

        The concatenated file is preferred and the per-slice parts are the
        fallback, because a run may leave a type unconcatenated (a killed run,
        or a file the data repository would refuse). A line that is not JSON
        raises: the writer appends whole lines, so a broken one means the file
        is not what it claims to be, and the cross-check must say so instead
        of quietly reading fewer records.
        """
        paths = [self.json_path(type_name)]
        if not os.path.exists(paths[0]):
            paths = sorted(glob.glob(os.path.join(
                self.root, "json", "parts", _safe_part(type_name),
                "*.ndjson")))
        if not paths:
            raise OSError("no NDJSON for " + str(type_name)[:40])
        for path in paths:
            with open(path, encoding="utf-8") as handle:
                for line in handle:
                    if not line.strip():
                        continue
                    loaded = json.loads(line)
                    if isinstance(loaded, dict):
                        yield loaded

    def load_report_sidecar(self):
        """{key: entry} for every report slice a previous run recorded.

        The sidecar is append-only and a line is written only after the
        slice's raw page and JSON are on disk, so a key in here is a slice
        whose evidence exists -- which is the report phase's form of the
        record path's invariant that every slice marked done is a slice the
        manifest describes. A line that is not JSON is skipped rather than
        fatal: a kill mid-append can leave one torn line, and the slice it
        belonged to is simply read again.

        Every entry is cut down to the sidecar's own schema, so a hand-edited
        file cannot widen what a later manifest carries.
        """
        out = {}
        try:
            with open(self.report_sidecar_path, encoding="utf-8") as handle:
                lines = handle.read().splitlines()
        except OSError:
            return out
        for line in lines:
            if not line.strip():
                continue
            try:
                loaded = json.loads(line)
            except ValueError:
                continue
            entry = sanitized_report_slice(loaded)
            if entry is not None:
                out[entry["key"]] = entry
        return out

    def append_report_slice(self, entry):
        """One slice's line, checked against the sidecar schema, flushed and
        fsynced before the call returns.

        The append IS the mark and it CARRIES the description, so the two
        cannot come apart the way the record path's manifest and checkpoint
        can: there is no window in which a slice counts as done without its
        evidence.
        """
        validate_report_slice(entry)
        append_ndjson_line(self.report_sidecar_path,
                           json.dumps(entry, ensure_ascii=False))
        return entry

    def load_report_file_shapes(self):
        """{relative report file: (column count, date axis)} of the response
        each stored `reports/*.json` holds NOW, read off the sidecar in order
        (the axis is None on every line an older version wrote).

        Every write of a report file is followed by the line that names it
        (`json.file`) and carries its `columns`, so the LAST line naming a
        file is the one whose response is in it -- which is how a root that
        overwrote a wide response with a default-layout one
        reads as holding the default layout. `ReportPhase.storage_name`
        decides from this where a new response may be written."""
        out = {}
        try:
            with open(self.report_sidecar_path, encoding="utf-8") as handle:
                lines = handle.read().splitlines()
        except OSError:
            return out
        for line in lines:
            if not line.strip():
                continue
            try:
                entry = sanitized_report_slice(json.loads(line))
            except ValueError:
                continue
            if entry is None:
                continue
            stored = (entry.get("json") or {}).get("file")
            columns = entry.get("columns")
            if (isinstance(stored, str) and _REPORT_FILE_RE.match(stored)
                    and isinstance(columns, int)
                    and not isinstance(columns, bool)):
                out[stored] = report_shape(columns, entry.get("date_axis"))
        return out

    # -- R5's probe results, durable -------------------------------------
    @property
    def probe_record_path(self):
        return os.path.join(self.root, PROBE_RECORD_NAME)

    def load_probe_records(self):
        """{report type: record} -- per type the LATEST FINISHED valid line
        of `PROBE_RECORD_NAME`, else its latest valid line; a torn or
        foreign line is skipped. A later unfinished re-probe is evidence and
        never hides the finished set an earlier line holds."""
        out = {}
        finished = {}
        try:
            with open(self.probe_record_path, encoding="utf-8") as handle:
                lines = handle.read().splitlines()
        except OSError:
            return out
        for line in lines:
            if not line.strip():
                continue
            try:
                entry = sanitized_probe_record(json.loads(line))
            except ValueError:
                continue
            if entry is not None:
                out[entry["type"]] = entry
                if (probe_finished(entry["measured"])
                        and not entry.get("kept_recorded")):
                    finished[entry["type"]] = entry
        out.update(finished)
        return out

    def append_probe_record(self, entry):
        """One type's probe result, checked, flushed and fsynced before the
        first slice of the type goes out."""
        if sanitized_probe_record(entry) is None:
            raise SchemaError("probe_record: not a probe record")
        append_ndjson_line(self.probe_record_path,
                           json.dumps(entry, ensure_ascii=False))
        return entry

    # -- what the run learned, and what was in flight --------------------
    @property
    def learned_path(self):
        return os.path.join(self.root, LEARNED_NAME)

    def load_learned(self):
        """[entry, ...] for every refusal a previous invocation LEARNED.

        Read on every invocation of the report phase, a resume included, so
        a learned child is never sent again to that type -- the resume half
        of "at most one wasted request per (type, child[, value])". A torn
        or foreign line is skipped (`sanitized_learned`): the cost of losing
        one is a single refused request that teaches it again.
        """
        out = []
        try:
            with open(self.learned_path, encoding="utf-8") as handle:
                lines = handle.read().splitlines()
        except OSError:
            return out
        for line in lines:
            if not line.strip():
                continue
            try:
                loaded = json.loads(line)
            except ValueError:
                continue
            entry = sanitized_learned(loaded)
            if entry is not None:
                out.append(entry)
        return out

    def append_learned(self, entry):
        """One learned refusal, checked, flushed and fsynced -- BEFORE the
        refused slice's own sidecar line is appended, so a kill between the
        two leaves the lesson and loses at most the refused line (whose
        request is then simply no longer in the plan), never the other way
        round: a refused line without its lesson would be skipped as
        recorded and the slice it describes never asked again."""
        if sanitized_learned(entry) != entry:
            raise SchemaError("learned: not a learned refusal")
        append_ndjson_line(self.learned_path,
                           json.dumps(entry, ensure_ascii=False))
        return entry

    @property
    def in_flight_path(self):
        return os.path.join(self.root, IN_FLIGHT_NAME)

    def load_in_flight(self):
        """The report slices a previous invocation had in flight when it
        ended, as [{key, from, to, fiscal_year}, ...]; [] when none.

        Written atomically, so it is never torn; anything that does not
        look like what `write_in_flight` writes is dropped entry by entry.
        """
        try:
            with open(self.in_flight_path, encoding="utf-8") as handle:
                loaded = json.load(handle)
        except (OSError, ValueError):
            return []
        if not isinstance(loaded, dict):
            return []
        out = []
        for item in loaded.get("slices") or ():
            entry = sanitized_in_flight(item)
            if entry is not None and entry not in out:
                out.append(entry)
        return out

    def write_in_flight(self, slices):
        """Replace the in-flight marker; an empty list removes the file."""
        entries = [sanitized_in_flight(item) for item in slices]
        if any(entry is None for entry in entries):
            raise SchemaError("in_flight: not an in-flight slice")
        if not entries:
            with contextlib.suppress(FileNotFoundError):
                os.remove(self.in_flight_path)
            return
        write_json_atomic(self.in_flight_path, {"slices": entries})

    # -- NDJSON ---------------------------------------------------------
    def open_part(self, type_name, label):
        return PartWriter(self.part_path(type_name, label))

    def concat(self, type_name, labels):
        """Build json/<Type>.ndjson from the slices recorded as done, in plan
        order. A type with no records still gets its (empty) file."""
        path = self.json_path(type_name)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        temp = path + ".tmp"
        lines = 0
        digest = hashlib.sha256()
        with open(temp, "wb") as out:
            for label in labels:
                part = self.part_path(type_name, label)
                if not os.path.exists(part):
                    continue
                with open(part, "rb") as handle:
                    for line in handle:
                        out.write(line)
                        digest.update(line)
                        lines += 1
            out.flush()
            os.fsync(out.fileno())
        os.replace(temp, path)
        return {"file": self.relative(path), "lines": lines,
                "sha256": digest.hexdigest()}

    # -- checkpoint and manifest ---------------------------------------
    def load_checkpoint(self):
        try:
            with open(self.checkpoint_path, encoding="utf-8") as handle:
                loaded = json.load(handle)
        except (OSError, ValueError):
            return {}
        checkpoint = {}
        if not isinstance(loaded, dict):
            return {}
        for name, entry in loaded.items():
            if name not in TARGETS_BY_NAME or not isinstance(entry, dict):
                continue
            slices = [s for s in entry.get("done_slices", [])
                      if isinstance(s, str) and _PRINT_SLICE_RE.match(s)]
            records = entry.get("records")
            checkpoint[name] = {
                "done_slices": slices,
                "records": int(records) if isinstance(records, int) else 0,
            }
        return checkpoint

    def write_checkpoint(self, checkpoint):
        write_json_atomic(self.checkpoint_path, checkpoint)

    def write_manifest(self, manifest):
        validate_manifest(manifest)
        write_json_atomic(self.manifest_path, manifest)

    def load_manifest(self):
        try:
            with open(self.manifest_path, encoding="utf-8") as handle:
                loaded = json.load(handle)
        except (OSError, ValueError):
            return {}
        return loaded if isinstance(loaded, dict) else {}


# ---------------------------------------------------------------------------
# manifest.json: checked against a schema before it is written, so record
# content cannot end up in it by accident
# ---------------------------------------------------------------------------

SCALAR = spike.SCALAR
SchemaError = spike.SchemaError

_RAW_FILE = {"file": SCALAR, "bytes": SCALAR, "sha256": SCALAR}
_SLICE_ENTRY = {
    "status": SCALAR, "method": SCALAR, "records": SCALAR, "pages": SCALAR,
    "seconds": SCALAR, "truncated": SCALAR, "qbxml_version": SCALAR,
    "raw": ("list", _RAW_FILE),
    # How many of the slice's records are an EMPTY `<XRet />` -- status
    # 0 and not one child (`records_without_content`). Present only when
    # there is at least one.
    "records_empty": SCALAR,
}
# Slice keys a carried-over entry gets only when the previous run wrote one.
_OPTIONAL_SLICE_KEYS = frozenset({"records_empty"})
_TYPE_ENTRY = {
    "family": SCALAR, "records": SCALAR, "seconds": SCALAR,
    "qbxml_version": SCALAR, "qbxml_fallback": SCALAR,
    "qbxml_parse_error": {"version": SCALAR, "statusCode": SCALAR,
                          "message": SCALAR},
    "planned_slices": ("list", SCALAR),
    "slices": ("map", _SLICE_ENTRY),
    "json": {"file": SCALAR, "lines": SCALAR, "sha256": SCALAR},
    # The type's done slices' `records_empty`, summed; only when > 0.
    "records_empty": SCALAR,
    # Counts, never a value: the types a parameterised request read its
    # references from, how many references it planned, how many candidates
    # were not a ListID; and how many OwnerIDs an owner-carrying request
    # sent.
    "parameters": {"sources": ("list", SCALAR), "values": SCALAR,
                   "rejected": SCALAR},
    "owner_ids": SCALAR,
}
# One report. `type` is the qbXML report type value, `num_rows`/`num_columns`
# are QuickBooks' own counts out of ReportRet and `rows` is ours; the figures
# themselves live in reports/<type>.json, never here. The report title and
# subtitle are deliberately not carried over: they are rendered text.
_REPORT_ENTRY = {
    "status": SCALAR, "request": SCALAR, "type": SCALAR,
    "fiscal_year": SCALAR,
    "from": SCALAR, "to": SCALAR, "statusCode": SCALAR, "message": SCALAR,
    "seconds": SCALAR, "num_rows": SCALAR, "num_columns": SCALAR,
    "rows": SCALAR, "qbxml_version": SCALAR,
    "raw": ("list", _RAW_FILE),
    "json": {"file": SCALAR, "bytes": SCALAR, "sha256": SCALAR},
}
# One line of the report sidecar: one slice of the plan. It is the
# per-slice evidence, so it carries more than the aggregate does -- and it
# carries only counts, keys, dates, status codes and redacted messages. The
# report's own rows live in reports/<key>.json and raw/reports/<key>-page-*,
# never here.
#
# `col_desc` is the number of `ColDesc` elements the response carried. It is a
# structural count, not record content (a column TITLE is QuickBooks' text and
# is deliberately not stored), and it is the free measurement that answers the
# one question no schema can: every subcolumn entry sends both
# a plain and an `IncludeSubcolumns` shape, so comparing the two shapes'
# `ColDesc` counts per type says whether QuickBooks returns the subcolumns
# without the child -- recoverable from this file afterwards, without
# re-running anything (see `subcolumn_comparison`).
_SIDECAR_ENTRY = {
    "key": SCALAR, "type": SCALAR, "enumeration": SCALAR, "request": SCALAR,
    "status": SCALAR, "scheme": SCALAR, "label": SCALAR, "basis": SCALAR,
    "variant": SCALAR, "columns": SCALAR,
    "from": SCALAR, "to": SCALAR, "fiscal_year": SCALAR,
    "statusCode": SCALAR, "message": SCALAR, "seconds": SCALAR,
    "rows": SCALAR, "num_rows": SCALAR, "num_columns": SCALAR,
    # `rows` counts EVERY row element (DataRow, TextRow, SubtotalRow,
    # TotalRow -- `count_rows`), so a response holding only its TotalRow
    # reads `rows: 1`. `data_rows` is the `DataRow`s alone
    # (`crosscheck.ColumnMap.data_rows`), the count `report_emptiness()`
    # compares with the records. Null on a line written by an older version.
    "data_rows": SCALAR,
    # For an event-dated report, whether the
    # response's own subtitle named the window the request asked
    # (`report_requests.modified_window_check`: ok, other_window,
    # unreadable); a verdict key, never QuickBooks' text. Null otherwise.
    "window_check": SCALAR,
    # What the request's window was FILTERING on -- `modified` when it
    # went out as `ReportModifiedDateRangeFilter` (the entered/last-modified
    # time, `reports.date_axis`), null for the date the transaction carries.
    # Null also on every line written by an older version, which is exactly
    # what makes an AuditTrail slice asked with `ReportPeriod` a DIFFERENT
    # request from the one this code sends (`ReportPhase.recorded`,
    # `storage_name`).
    "date_axis": SCALAR,
    "col_desc": SCALAR, "qbxml_version": SCALAR,
    "split_of": SCALAR, "split_reason": SCALAR, "split_grain": SCALAR,
    "split_into": SCALAR, "depth": SCALAR, "attempts": SCALAR,
    # `--retry-refused`. The three fields are what keeps the FIRST outcome --
    # the measurement that justified changing the plan -- next to the second
    # one instead of behind it: the sidecar is append-only so both lines
    # survive in the file, but the aggregates read one line per key, and a
    # retry that answered `done` would otherwise erase the refusal it
    # answers. `retried` is also the no-loop guarantee, and it is a property
    # of the RECORDED line rather than of a counter in memory: a line that
    # carries it is never re-asked again, by this invocation or any later one.
    "retried": SCALAR, "retry_of_status": SCALAR, "retry_of_code": SCALAR,
    # The element names a refusal quoted (3151's element, 3152's element and
    # value), kept under the two gates above. This is the fact
    # `gen_child_validity.py` otherwise has to infer by difference -- and
    # could not infer at all for the nine types refused in every shape.
    "refused_elements": ("list", SCALAR),
    # What THIS refused slice taught, as `child=value` (the lesson is in
    # `report-learned.ndjson` before this line is written). It is what makes a
    # refusal answered rather than merely explained: the line is re-asked
    # (`Extractor._learned_reask`) and stops counting as ours
    # (`LearnedRefusals.resolves`) only through a lesson it taught itself.
    "learned": ("list", SCALAR),
    # The request's own basis and fanned-out children, as
    # `child=value` -- schema names and enumerated values only.
    "sent": ("list", SCALAR),
    "raw": ("list", _RAW_FILE),
    "json": {"file": SCALAR, "bytes": SCALAR, "sha256": SCALAR},
}
# One report TYPE in the manifest: the aggregate of its slices. There is one
# aggregate per report type rather than one entry per slice, because a
# manifest a human cannot read is a manifest nobody checks -- and nothing is
# summarised away, because every slice keeps its own line in the sidecar and
# `report_aggregates()` recomputes these numbers from exactly those lines.
_REPORT_TYPE_ENTRY = {
    "request": SCALAR, "enumeration": SCALAR, "planned": SCALAR,
    "recorded": SCALAR, "rows": SCALAR, "seconds": SCALAR,
    "sub_slices": SCALAR, "columns": SCALAR, "columns_bounded": SCALAR,
    "columns_independent": SCALAR, "probe_requests": SCALAR,
    # A point-in-time slice's older period children (never data) and
    # its parents still standing `split` (never answered).
    "superseded_sub_slices": SCALAR, "position_splits": SCALAR,
    # The probe's own refusals, as QuickBooks worded them: the status codes,
    # the candidate columns it named invalid and the element names it named
    # that are not columns. Schema vocabulary only -- `QBStatus` keeps a
    # quoted span solely when it follows `element`/`enumerated value` AND is
    # in `reports.SCHEMA_VOCABULARY`.
    "refused_codes": ("list", SCALAR), "refused_columns": ("list", SCALAR),
    "refused_elements": ("list", SCALAR),
    # QuickBooks' own words per probe refusal, redacted by `qbxml._message`
    # on the way out of `QBStatus`. Stored because a status code without its
    # message can say nothing about WHY: a 3262 names no element at all, so
    # `refused_elements` stays empty and the only record of WHY would be the
    # bare number.
    "refused_messages": ("list", SCALAR),
    # The documented-restricted columns this type was never asked for and
    # the reason key that says why (`reports.RESTRICTED_COLUMNS`, ProGuide
    # pages 113-114). An accepted set short of a column is never silent.
    "excluded_columns": ("list", SCALAR), "excluded_reason": SCALAR,
    # Recorded slices of this type whose own `columns` count is not the
    # accepted set this invocation measured. 0 inside one invocation; a
    # resume is the only thing that can make it non-zero.
    "columns_mismatched": SCALAR,
    "columns_feature_gap": SCALAR,
    # Whether the accepted set's column map was seen to hold
    # (`integral`, `converged`, or null) and whether the value guard had
    # rows to check (`columns_value_checked`), the requested columns
    # left out because QuickBooks mis-described its columns with them
    # (reason `column_map_broken` -- one it declared no column for included,
    # by the declared-set rule), and the probe period (a busy month of the
    # run's own records).
    "columns_integrity": SCALAR, "columns_value_checked": SCALAR,
    "columns_broken": ("list", SCALAR),
    "probe_period": ("list", SCALAR),
    # The busiest month the converged set was confirmed over, and the
    # verdict (True mapped, False converged again there, None not asked).
    "confirmation_period": ("list", SCALAR), "columns_confirmed": SCALAR,
    # The proof columns that did not map even alone, and the probe's
    # per-request trace (counts and schema names only).
    "columns_required_broken": ("list", SCALAR),
    # Columns QuickBooks silently ignored (not offered by
    # the report), and columns whose addition emptied or refused the answer
    # (`Name=code` when refused).
    "columns_not_offered": ("list", SCALAR),
    "columns_empties_report": ("list", SCALAR),
    # A set taken from the root (`record` / `manifest`) instead of a
    # probe of this invocation, and a re-probe that failed while it stood.
    "columns_reused": SCALAR, "columns_reprobe_failed": SCALAR,
    "probe_trace": ("list", {"requested": SCALAR, "declared": SCALAR,
                             "rows": SCALAR, "integral": SCALAR,
                             "missing": ("list", SCALAR),
                             "clashing": ("list", SCALAR),
                             "refused": SCALAR}),
    # The type's learned refusals (`child=value`) and its slices still
    # refused for a reason of ours that no lesson answered.
    "learned": ("list", SCALAR), "our_request_refused": SCALAR,
    "unclassified_refused": SCALAR,
    # Slices refused with a combination Intuit DOCUMENTS as invalid
    # (3153 on a Balance Sheet budget with a criterion other than Accounts,
    # ProGuide page 106): still sent, code recorded, fails nothing.
    "documented_refused": SCALAR,
    # R5: "record the accepted set per type in the manifest". The names
    # themselves, not only how many: they are schema enumeration values, and
    # a count would not say WHICH column QuickBooks refused.
    "accepted_columns": ("list", SCALAR),
    "statuses": ("map", SCALAR),
    "status_codes": ("map", SCALAR),
    "col_desc": {"plain": ("list", SCALAR), "subcolumns": ("list", SCALAR),
                 "pairs": SCALAR, "same": SCALAR},
}
# A report key, as the sidecar and the filesystem see it: a planned key (at
# most 60, because `manifest.json`'s map keys are) or a planned key plus one
# sub-slice label, and in both cases a path component, so the limit is
# `_SAFE_PART_RE`'s 80 characters. The suite asserts this agrees with
# `report_requests._SUB_KEY_RE` and with `_SAFE_PART_RE`.
_SIDECAR_KEY_RE = re.compile(r"\A[A-Za-z0-9_]{1,80}\Z")
# One reconciled type: two counts, the verdict, where the baseline came from
# and -- when they differ for a reason the manifest itself documents -- which
# reason. Nothing free-text: `note` comes from NOTES.
_RECONCILE_ENTRY = {
    "extracted": SCALAR, "spike": SCALAR, "match": SCALAR, "source": SCALAR,
    "missing": SCALAR, "note": SCALAR, "excused": SCALAR,
}
# Why a cross-check could not be made, as a list of {reason, count}: a LIST
# and not a map, because a reason's key here is a key of
# `crosscheck.CROSSCHECK_REASONS` and the counts are what a reader acts on.
_CROSSCHECK_REASONS = ("list", {"reason": SCALAR, "count": SCALAR})
# The Journal cross-checks (R3 and the posting pass). `by_report_type`
# carries QuickBooks' OWN transaction-type labels ("Bill Pmt -Check"), which
# are a product vocabulary and not record data -- bounded by
# `crosscheck._LABEL_RE`, so a row value cannot reach the manifest through
# that slot. `by_record_type` carries our own type names.
# `mapping` is the DERIVED label->type correspondence (R3): an output of the
# matched pairs, read by nothing.
_JOURNAL_SECTION = {
    "checked": SCALAR, "reason": SCALAR,
    "slices": {"seen": SCALAR, "read": SCALAR, "unreadable": SCALAR,
               "empty": SCALAR, "named": ("list", SCALAR),
               "without_account_column": SCALAR,
               "account_column_missing": ("list", SCALAR)},
    "passes": ("map", SCALAR),
    "rows": SCALAR, "rows_without_txn": SCALAR, "rows_without_amount": SCALAR,
    "rows_attributed_to_previous_txn": SCALAR,
    "rows_without_account": SCALAR,
    "report_txns": SCALAR, "extracted_txns": SCALAR, "matched": SCALAR,
    "journal_only": SCALAR, "records_only": SCALAR,
    # {type: TxnIDs} R3 took from TransactionQuery's
    # rows because that type's records came back empty.
    "extracted_from_transaction_rows": ("map", SCALAR),
    # The posting pass's result. Two shapes, told apart by `status`: `measured`
    # carries the four counters, `not_applicable` carries the reason key and
    # the status code QuickBooks refused the element with. Four counters that
    # would all read 0 with `neither` holding every matched transaction are
    # not reported, because a classification nobody made must not look like
    # one that found nothing (`crosscheck.POSTING_NOT_APPLICABLE`).
    "posting": {"status": SCALAR, "reason": SCALAR, "code": SCALAR,
                "posting_only": SCALAR, "nonposting_only": SCALAR,
                "both": SCALAR, "neither": SCALAR},
    # Where each Journal slice's basis came from (`crosscheck.BASIS_SOURCES`):
    # `stated` is the plan's own value, which only a root written by an older
    # version (one that still sent `ReportBasis` for the Journal) can have,
    # and `reported` is
    # QuickBooks' own `ReportRet -> ReportBasis`, which is where every slice
    # of a plan that cannot state it reads its basis from. A counter that
    # cannot be non-zero is left out rather than printed as a 0.
    "basis_source": ("map", SCALAR),
    # What each Journal slice's `ReportRet ->
    # ReportBasis` echoed (`crosscheck.BASIS_ECHOES`); recorded, scopes
    # nothing -- the Journal is basis-free.
    "basis_echoed": ("map", SCALAR),
    "by_report_type": ("list", {"label": SCALAR, "txns": SCALAR,
                                "matched": SCALAR}),
    "by_record_type": ("list", {"type": SCALAR, "txns": SCALAR,
                                "in_journal": SCALAR}),
    "mapping": ("list", {"label": SCALAR, "type": SCALAR, "support": SCALAR,
                         "conflicts": SCALAR}),
    "unmapped_labels": ("list", {"label": SCALAR, "txns": SCALAR}),
    "label_conflicts": SCALAR,
    "balance": {"basis": SCALAR, "pass": SCALAR, "rows": SCALAR,
                "rows_summed": SCALAR,
                "txns": SCALAR, "balanced": SCALAR, "unbalanced": SCALAR,
                "single_row_txns": SCALAR, "nonposting": SCALAR,
                "nonposting_txns": SCALAR,
                "nonposting_unbalanced": SCALAR},
    "unreadable_types": ("list", SCALAR),
    "findings": {"file": SCALAR, "lines": SCALAR, "truncated": SCALAR},
    # QuickBooks' own posting transactions against
    # the Journal. Counts only; the absent TxnIDs are in the findings file.
    "posting_pass": {"status": SCALAR, "txns": SCALAR, "in_journal": SCALAR,
                     "absent": SCALAR},
    "reasons": _CROSSCHECK_REASONS,
}
# R2. Accounts are COUNTED and never named: an account name is closer to
# record content than a report type is, and the counts plus the findings file
# are everything a reader needs.
_TRIAL_BALANCE_SECTION = {
    "checked": SCALAR, "reason": SCALAR, "form": SCALAR, "basis": SCALAR,
    "slices": {"seen": SCALAR, "compared": SCALAR, "skipped_basis": SCALAR,
               "skipped_column_grain": SCALAR, "without_figures": SCALAR,
               "unreadable": SCALAR, "sign_ambiguous": SCALAR},
    "signs": ("map", SCALAR),
    "accounts": {"detail": SCALAR, "unresolved_detail": SCALAR,
                 "unresolved_reported": SCALAR, "ambiguous_names": SCALAR,
                 "classes": ("map", SCALAR)},
    # Which account carries QuickBooks' virtual
    # year-end close and how that was established (`crosscheck.CLOSE_SOURCES`).
    "close": {"source": SCALAR, "accounts": SCALAR},
    "compared": SCALAR, "matched": SCALAR, "mismatched": SCALAR,
    "unparseable_rows": SCALAR,
    "window": ("map", SCALAR), "inconsistent_window": SCALAR,
    "reasons": _CROSSCHECK_REASONS,
}
# R2-Cash: the same comparison at Cash, plus the ledger
# block -- what the Cash-basis GeneralLedger slices gave. Counts only.
_TRIAL_BALANCE_CASH_SECTION = dict(_TRIAL_BALANCE_SECTION, ledger={
    "slices": {"seen": SCALAR, "read": SCALAR, "skipped_basis": SCALAR,
               "skipped_unplanned": SCALAR, "named": ("list", SCALAR)},
    "rows": SCALAR, "rows_summed": SCALAR, "rows_without_txn": SCALAR,
    "rows_attributed_to_previous_txn": SCALAR,
    "rows_without_amount": SCALAR, "rows_without_account": SCALAR,
})
MANIFEST_SCHEMA = {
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
    # The company file's base name only (the same field spike.py already
    # reports); the company record itself is in json/Company.ndjson.
    "company_file": SCALAR,
    "arguments": {
        "only": ("list", SCALAR), "limit": SCALAR, "from_year": SCALAR,
        "to_year": SCALAR, "attachments": SCALAR, "resumed": SCALAR,
        "gap_variants": SCALAR, "retry_refused": SCALAR,
        "stall_seconds": SCALAR, "auto_recover": SCALAR,
        # The company file this run accepted, as a path. The top-level
        # `company_file` stays the base name; this one is what lets a
        # `--resume` / `--reports-only` name the file on its first open.
        # The manifest is extract payload (outside the repository, never
        # committed), which is why a path may be in it.
        "company_file_path": SCALAR,
    },
    "slices_source": SCALAR,
    "sessions_opened": SCALAR,
    # Sessions reopened after a dead one, on the accepted company file.
    "sessions_reopened": SCALAR,
    "records_total": SCALAR,
    "types": ("map", _TYPE_ENTRY),
    "attachments": {
        "mode": SCALAR, "roots": SCALAR, "txn_folders": SCALAR,
        "files": SCALAR, "bytes": SCALAR, "errors": SCALAR,
        "probe": ("list", {"path": SCALAR, "files": SCALAR,
                           "total_bytes": SCALAR}),
    },
    "reports": ("map", _REPORT_ENTRY),
    # The plan: one aggregate per report type, and the phase's own
    # bookkeeping. `report_plan.sidecar` says where the per-slice evidence is.
    "report_types": ("map", _REPORT_TYPE_ENTRY),
    "report_plan": {
        "planned": SCALAR, "sent": SCALAR, "max_requests": SCALAR,
        "cap_reached": SCALAR, "manifest_every": SCALAR,
        "resumed": SCALAR, "sub_slices": SCALAR, "resumed_splits": SCALAR,
        "retried": SCALAR,
        # The refusals this root learned, with their evidence.
        "learned": ("list", {"type": SCALAR, "child": SCALAR, "value": SCALAR,
                             "code": SCALAR, "source": SCALAR,
                             "key": SCALAR}),
        "learned_reasked": SCALAR, "in_flight_resumed": SCALAR,
        "died_reasked": SCALAR, "position_reasked": SCALAR,
        # The per-type child-validity gate (`reports.child_validity_coverage`)
        # plus the header of the table it read, so a manifest says WHICH
        # measurement the plan rests on and how much of the plan rests on no
        # measurement at all. `refused_planned` must be empty.
        "child_validity": {
            "pairs": SCALAR, "accepted": SCALAR, "unmeasured": SCALAR,
            "refused": SCALAR, "refused_planned": ("list", SCALAR),
            "refused_documented": SCALAR,
            "types_unmeasured": ("list", SCALAR),
            "types_refused_whole_shape": ("list", SCALAR),
            "table": ("map", SCALAR),
        },
        # The documented layer (`reports.documented_effect`): `needs` maps a
        # report type held back to the Required child it needs.
        "documented": {
            "rules": SCALAR, "inert": SCALAR, "removed": ("list", SCALAR),
            "undated": ("list", SCALAR), "needs": ("map", SCALAR),
            "conflicts": ("list", SCALAR), "table": ("map", SCALAR),
        },
        # The positive half (`reports.shape_provenance`): per class, how many
        # report TYPES and how many REQUESTS go out on a shape QuickBooks has
        # already answered. `requests.unmeasured == 0` is the repeatable run.
        # `provisional` is the caveat: a type whose accepted column set was
        # measured while R5's probe was `bounded` has a floor, not the truth.
        "shape_source": {
            "table": SCALAR, "types": ("map", SCALAR),
            "requests": ("map", SCALAR), "provisional": SCALAR,
            "provisional_types": ("list", SCALAR),
            "types_unmeasured": ("list", SCALAR),
        },
        "stopped": SCALAR, "seconds": SCALAR,
        "sidecar": {"file": SCALAR, "lines": SCALAR},
        "grid": {"first_month": SCALAR, "first_month_source": SCALAR,
                 "first_fy": SCALAR, "last_fy": SCALAR, "months": SCALAR,
                 "as_of_dates": SCALAR, "from": SCALAR, "to": SCALAR},
        "probe": {"types": SCALAR, "requests": SCALAR, "worst_case": SCALAR,
                  "budget": SCALAR, "candidates": SCALAR,
                  "bounded": ("list", SCALAR),
                  "not_independent": ("list", SCALAR),
                  "empty": ("list", SCALAR), "failed": ("list", SCALAR),
                  "feature_gap": ("list", SCALAR),
                  "excluded": ("list", SCALAR),
                  "excluded_reasons": ("list", SCALAR),
                  "no_rows": ("list", SCALAR),
                  "converged_empty": ("list", SCALAR),
                  "required_broken": ("list", SCALAR),
                  "no_blank": ("list", SCALAR),
                  "converged": ("list", SCALAR),
                  "reconverged": ("list", SCALAR),
                  "unconfirmed": ("list", SCALAR),
                  "column_map_broken": ("list", SCALAR),
                  "reused": ("list", SCALAR),
                  "reprobe_failed": ("list", SCALAR),
                  "periods": ("list", SCALAR)},
        "fiscal_year": {"ok": SCALAR, "reason": SCALAR, "key": SCALAR,
                        "requests": SCALAR, "planned": ("list", SCALAR),
                        "reported": ("list", SCALAR)},
        # `slicing` is the scheme the slices were laid out by
        # (`row_sized` or `quarterly`), `source` why (`records`,
        # `no_records`, `records_unreadable`), with the cap, the factor and
        # the planned slice count.
        "cash_ledger": {"slicing": SCALAR, "source": SCALAR, "cap": SCALAR,
                        "factor": SCALAR, "slices": SCALAR},
        "statuses": ("map", SCALAR),
    },
    "reconcile": {
        "spike_file": SCALAR, "restrictions": ("list", SCALAR),
        "matched": SCALAR, "total": SCALAR,
        "mismatched": ("list", SCALAR), "excused": ("list", SCALAR),
        "types": ("map", _RECONCILE_ENTRY), "summary": SCALAR,
        # The two cross-checks (R2, R3, the posting pass). Counts, type names,
        # QuickBooks' own transaction-type labels and reason keys -- never a
        # `TxnID`, an account name or an amount, which go to
        # CROSSCHECK_FINDINGS_NAME inside the extract root.
        "journal": _JOURNAL_SECTION,
        "trial_balance": _TRIAL_BALANCE_SECTION,
        "trial_balance_cash": _TRIAL_BALANCE_CASH_SECTION,
    },
    # "error_classes" is added below, next to the tables it is derived from
    # (ERROR_CLASSES + REPORT_CLASSES): a class that exists in the table and
    # not in the schema is a manifest the run cannot write, so such a class
    # would end the run at its first write.
    # Why this run verified nothing, when it was a full one: the keys of
    # UNVERIFIED_REASONS and nothing else.
    "unverified": ("list", SCALAR),
    # Per `records_without_content` type, whether its content was
    # proven read elsewhere (`empty_shell_proof`); counts and keys only.
    "records_without_content": ("map", {
        "records": SCALAR, "empty": SCALAR, "in_transaction_rows": SCALAR,
        "in_journal": SCALAR, "proven_elsewhere": SCALAR, "why": SCALAR}),
    # Per judged report type, how many `done` slices carried no
    # DataRow and how many of those the records say should have
    # (`report_emptiness`); counts and keys only.
    "report_emptiness": ("map", {
        "basis": SCALAR, "slices": SCALAR, "empty": SCALAR,
        "expected_empty": SCALAR, "unknown": SCALAR,
        "unknown_expected": SCALAR, "gated": SCALAR}),
    # Per event-dated report type, how many `done`
    # slices carried a `window_check`, how many named another window and how
    # many named none we could read (`report_filter_checks`); counts only.
    "report_filter": ("map", {
        "checked": SCALAR, "other_window": SCALAR, "unreadable": SCALAR}),
    "errors": ("list", {"step": SCALAR, "statusCode": SCALAR,
                        "message": SCALAR, "class": SCALAR}),
}


def validate_manifest(manifest):
    spike._check(manifest, MANIFEST_SCHEMA, "manifest")


def validate_report_slice(entry):
    """One sidecar line, against the same schema machinery the manifest uses.

    So the no-record-content rule holds for the sidecar too: a key the schema
    does not name, or a value that is not a scalar, raises before the line is
    appended.
    """
    spike._check(entry, _SIDECAR_ENTRY, "report_slice")
    if not isinstance(entry.get("key"), str) or not _SIDECAR_KEY_RE.match(
            entry["key"]):
        raise SchemaError("report_slice: not a report key")
    report_status(entry.get("status"))
    split_reason_of(entry.get("split_reason"))


def sanitized_report_slice(entry):
    """A sidecar line read back, cut down to the schema's own keys.

    A hand-edited or half-written line cannot widen what the manifest's
    aggregates are computed from, and a line whose key or status is not one we
    could have written is dropped entirely -- the slice is then read again,
    which is cheap and correct.
    """
    if not isinstance(entry, dict):
        return None
    out = {}
    for key, shape in _SIDECAR_ENTRY.items():
        value = entry.get(key)
        if shape == SCALAR and isinstance(value, (str, int, float, bool,
                                                  type(None))):
            out[key] = value
        elif key == "refused_elements" and isinstance(value, list):
            # Re-gated on the way back IN as well: a hand-edited sidecar
            # cannot widen what the manifest is computed from, so only names
            # the schema vocabulary defines survive a read.
            out[key] = [item for item in value
                        if isinstance(item, str)
                        and item in reports.SCHEMA_VOCABULARY]
        elif key in ("learned", "sent") and isinstance(value, list):
            out[key] = [item for item in value if isinstance(item, str)
                        and _LESSON_RE.match(item)
                        and item.split("=", 1)[0]
                        in report_requests.REPORT_ELEMENTS]
        elif key == "raw" and isinstance(value, list):
            out["raw"] = [
                {k: v for k, v in item.items() if k in _RAW_FILE
                 and isinstance(v, (str, int, float, bool, type(None)))}
                for item in value if isinstance(item, dict)]
        elif key == "json" and isinstance(value, dict):
            out["json"] = {k: v for k, v in value.items()
                           if k in ("file", "bytes", "sha256")
                           and isinstance(v, (str, int, float, bool,
                                              type(None)))}
    if not isinstance(out.get("key"), str) or not _SIDECAR_KEY_RE.match(
            out["key"]):
        return None
    if out.get("status") not in REPORT_STATUSES:
        return None
    return out


# --- the run corrects itself when QuickBooks names a child it refuses -------
#
# The two tables (`data/report-child-validity.txt`, measured; and
# `data/report-documented-validity.txt`, Intuit's) take out everything that
# is KNOWN. What neither knows -- another QuickBooks version, another edition,
# a report type that behaves differently on another company file -- would
# cost every slice of the type: one refusal per slice, all recorded, and an
# exit code of 0 for most types. So a refusal that NAMES a child of our own
# request (3151 the element, 3152 one value of it) is learned the moment it
# arrives:
#
#   * the child (3151: every value the type sends; 3152: the named value)
#     leaves that type's plan through the SAME door the measured table uses
#     (`reports.effective_plan(refused=...)`), so a learned refusal and a
#     folded-in one produce the same request bodies;
#   * the refused slice is asked again once without it, every later slice of
#     the type is built without it, and two variants that become identical
#     (`_Accrual` and `_Cash` once `ReportBasis` is gone) collapse into one
#     request by construction -- the plan builds one, it does not dedupe two;
#   * the lesson is appended to `report-learned.ndjson` BEFORE the refused
#     line, and every invocation reads it back, so a resume never sends the
#     child again and never loses the re-ask (see `Extractor._learned_reask`).
#
# What it never does: drop a child QuickBooks did not name (the named element
# must be one this very request carried), drop a required child (there would
# be no legal request left -- the refusal stays, and fails the run), drop a
# column (the R5 probe's business), or act on a refusal that names nothing
# (3262, 3250: the company file's own state). A child either table already
# removed cannot be named, because no request carries it any more.
LEARNED_NAME = "report-learned.ndjson"
# The report slices whose request was out when QuickBooks' crash dialog
# appeared. A crash blocks the COM call until somebody dismisses the dialog
# (hours, with nothing written), so a bare KILL and `--resume` would re-read
# the slice that was in flight with the identical request, i.e. the request
# that had just crashed QuickBooks. The watch thread writes the slice here
# the moment it sees the dialog (`StallWatch.crash_record`), and a resume
# re-asks it one rung smaller. A plain kill writes nothing, so it resumes
# the slice as it was.
IN_FLIGHT_NAME = "report-in-flight.json"
LEARNED_SOURCES = ("slice", "probe")
_LEARNED_ENTRY = ("type", "child", "value", "code", "source", "key",
                  "from", "to", "fiscal_year")
_LEARNED_VALUE_RE = re.compile(r"\A[A-Za-z0-9]{1,40}\Z")
# One lesson as a refused line carries it: `child=value`.
_LESSON_RE = re.compile(r"\A[A-Za-z0-9]{1,60}=[A-Za-z0-9]{1,40}\Z")


def line_lessons(line):
    """{(child, value), ...} a recorded refused line itself taught."""
    out = set()
    for item in line.get("learned") or ():
        if isinstance(item, str) and _LESSON_RE.match(item):
            child, value = item.split("=", 1)
            out.add((child, value))
    return out


def _date_or_none(value):
    return value is None or (isinstance(value, str)
                             and bool(_DATE_RE.match(value)))


def _year_or_none(value):
    return value is None or (isinstance(value, int)
                             and not isinstance(value, bool)
                             and 1900 <= value <= 2200)


def sanitized_learned(entry):
    """One `report-learned.ndjson` line, or None when it is not one we write.

    Schema vocabulary, codes and keys only: the type is a vendored report
    type, the child a report element the request builders may emit, the
    value an enumerated value or `1`, and the code one of
    `reports.OUR_REQUEST_CODES`. Nothing here can carry record content.
    """
    if not isinstance(entry, dict) or set(entry) != set(_LEARNED_ENTRY):
        return None
    out = {key: entry[key] for key in _LEARNED_ENTRY}
    code = out["code"]
    if not (isinstance(out["type"], str)
            and out["type"] in reports.REGISTRY_BY_TYPE
            and isinstance(out["child"], str)
            and out["child"] in report_requests.REPORT_ELEMENTS
            and isinstance(out["value"], str)
            and _LEARNED_VALUE_RE.match(out["value"])
            and isinstance(code, int) and not isinstance(code, bool)
            and code in reports.OUR_REQUEST_CODES
            and out["source"] in LEARNED_SOURCES
            and isinstance(out["key"], str)
            and _SIDECAR_KEY_RE.match(out["key"])
            and _date_or_none(out["from"]) and _date_or_none(out["to"])
            and _year_or_none(out["fiscal_year"])):
        return None
    return out


def sanitized_in_flight(entry):
    """One in-flight slice ({key, from, to, fiscal_year}), or None."""
    if not isinstance(entry, dict):
        return None
    out = {"key": entry.get("key"), "from": entry.get("from"),
           "to": entry.get("to"), "fiscal_year": entry.get("fiscal_year")}
    if not (isinstance(out["key"], str) and _SIDECAR_KEY_RE.match(out["key"])
            and _date_or_none(out["from"]) and _date_or_none(out["to"])
            and _year_or_none(out["fiscal_year"])):
        return None
    return out


def in_flight_of(planned):
    """The marker entry for one planned slice: its key and its period, the
    same identity `ReportPhase.recorded` compares a sidecar line by."""
    return {"key": planned.key, "from": planned.from_date,
            "to": planned.to_date, "fiscal_year": planned.fiscal_year}


def sent_children(planned):
    """{child: value} for every child of this request that is ours to name,
    besides the type element, the period and the columns: the basis and the
    fanned-out children. Exactly what a learned refusal can take out."""
    sent = {child: str(value) for child, value in planned.children}
    if planned.basis:
        sent["ReportBasis"] = str(planned.basis)
    return sent


def append_ndjson_line(path, text):
    """Append one line to an append-only NDJSON file, flushed and fsynced.

    A kill mid-append can leave the file's last line torn -- no trailing
    newline -- and a naive next append would glue its own line onto it, so
    the loader would skip BOTH as one unparseable line: the new slice (or
    lesson) would be lost with the torn one. So the file's last byte is
    read first and a missing newline is written before the line, which
    leaves the torn line on its own (skipped) and the new one whole.
    """
    prefix = ""
    try:
        with open(path, "rb") as handle:
            handle.seek(0, os.SEEK_END)
            if handle.tell():
                handle.seek(-1, os.SEEK_END)
                if handle.read(1) != b"\n":
                    prefix = "\n"
    except OSError:
        pass                # no file yet: the append creates it
    with open(path, "a", encoding="utf-8") as handle:
        handle.write(prefix + text + "\n")
        handle.flush()
        os.fsync(handle.fileno())


class LearnedRefusals:
    """The refusals this extract root LEARNED, and the plan they make.

    Loaded from `report-learned.ndjson` (the authority, append-only), so the
    plan a resumed invocation builds is the plan the killed one had reached.
    The plan is `reports.effective_plan()` with the learned rows added to the
    measured table's -- the same function, so a learned row and a row
    `gen_child_validity.py` later folds into the table produce the same
    request bodies.

    **Keys.** A key only names what VARIES between a type's requests, and a
    learned 3152 can leave a fanned-out child with ONE value -- recomputing
    "what varies" would then drop that value from every remaining key, and a
    slice already answered as `Journal_m200002_Posting` would be planned
    again as `Journal_m200002` and asked twice. So the key's varying set is
    frozen at the plan BEFORE anything was learned (`varying()`), and a key
    changes only where a learned child really left the request -- and since
    a child is never learned while a slice that carried it stands answered
    (`Extractor._learnable`), no answered slice ever changes key.
    """

    def __init__(self, store=None):
        self.store = store
        self.entries = []
        self.refused = {}
        self._plan = None
        self._base = None
        for entry in (store.load_learned() if store is not None else ()):
            self._add(entry)

    def _add(self, entry):
        pairs = self.refused.setdefault(entry["type"], {})
        pair = (entry["child"], entry["value"])
        if pair in pairs:
            return False
        pairs[pair] = entry["code"]
        self.entries.append(entry)
        self._plan = None
        return True

    def children(self, report_type):
        return {child for child, _value in self.refused.get(report_type, {})}

    def overlay(self, extra=None):
        """The measured table's refusals plus the learned ones (plus
        `extra`, {type: {(child, value): code}}, for a trial build)."""
        merged = {name: dict(pairs)
                  for name, pairs in reports.REFUSED_CHILD_VALUES.items()}
        for source in (self.refused, extra or {}):
            for name, pairs in source.items():
                merged.setdefault(name, {}).update(pairs)
        return merged

    def base(self):
        """The plan before anything was learned: `reports.effective_plan()`
        on the measured and documented tables alone."""
        if self._base is None:
            self._base = reports.effective_plan()
        return self._base

    def plan_entries(self):
        if self._plan is None:
            self._plan = (reports.effective_plan(refused=self.overlay())
                          if self.refused else self.base())
        return self._plan

    def entry(self, report_type):
        return next((entry for entry in self.plan_entries()
                     if entry.report_type == report_type), None)

    def varying(self):
        return {entry.report_type: {child for child, values
                                    in entry.extra.items() if len(values) > 1}
                for entry in self.base()}

    def builds_with(self, report_type, pairs):
        """True when the plan still has a legal shape with `pairs` added.

        `effective_plan` raises when a refused child is REQUIRED by its own
        request; such a refusal is not learnable (we may neither send the
        child nor omit it) and stays a refusal, which fails the run."""
        extra = {report_type: {pair: 0 for pair in pairs}}
        try:
            reports.effective_plan(refused=self.overlay(extra))
        except AssertionError:
            return False
        return True

    def learn(self, entries):
        """Append each new lesson (fsynced) and take it into the plan."""
        added = []
        for entry in entries:
            pair = (entry["child"], entry["value"])
            if pair in self.refused.get(entry["type"], {}):
                continue
            if self.store is not None:
                self.store.append_learned(entry)
            self._add(entry)
            added.append(entry)
        return added

    def resolves(self, line):
        """True when this recorded refusal was answered by a lesson IT
        TAUGHT (`learned` on the line), and that lesson is in this root's
        plan: the request it describes is not sent any more, and the slice's
        period is asked by its re-ask. A refusal that taught nothing -- it
        named nothing, it named a child the request did not carry, or its
        lesson was a contradiction -- is never resolved, whatever else was
        learned for its type."""
        lessons = line_lessons(line)
        known = self.refused.get(line.get("type"), {})
        return bool(lessons) and all(pair in known for pair in lessons)

    def section(self):
        """`report_plan.learned`: every lesson with its evidence."""
        return [{key: entry[key] for key in
                 ("type", "child", "value", "code", "source", "key")}
                for entry in self.entries]

    def type_lessons(self, report_type):
        return sorted("%s=%s" % pair for pair in self.refused.get(report_type,
                                                                  {}))


def sanitized_slice_entry(entry):
    """A slice entry read back from a previous run's manifest, cut down to
    the schema's own keys so a hand-edited file cannot widen it."""
    if not isinstance(entry, dict):
        return None
    out = {}
    for key, shape in _SLICE_ENTRY.items():
        value = entry.get(key)
        if key in _OPTIONAL_SLICE_KEYS and value is None:
            continue
        if shape == SCALAR and isinstance(value, (str, int, float, bool,
                                                  type(None))):
            out[key] = value
        elif key == "raw" and isinstance(value, list):
            out["raw"] = [
                {k: v for k, v in item.items() if k in _RAW_FILE
                 and isinstance(v, (str, int, float, bool, type(None)))}
                for item in value if isinstance(item, dict)]
    return out or None


# ---------------------------------------------------------------------------
# Errors and status
# ---------------------------------------------------------------------------

# The role `qbxml.named_tokens` gives an element name, as opposed to the
# enumerated value of a 3152. Named here so the two are never compared as
# bare strings in two places.
_ELEMENT_ROLE = "element"


class QBStatus(QBError):
    """A response whose statusCode is not 0 (ok) or 1 (nothing matched):
    a result to record, not a transport failure to retry."""

    def __init__(self, status_code, message):
        self.status_code = status_code
        # The offending element is the ONE fact that makes a refusal
        # diagnosable, and throwing it away would force R5's probe into a
        # blind bisect over every candidate column. QuickBooks names it:
        # 3151 is `Cannot use the element "X" in this request.` and 3152 is
        # `The enumerated value "V" may not be used in the element "E" ...`.
        # So the message keeps a quoted span that follows one of those two
        # phrases AND is a name in `reports.SCHEMA_VOCABULARY` -- two tables,
        # not a judgement -- and everything else stays redacted.
        vocabulary = reports.SCHEMA_VOCABULARY
        self.status_message = _message(message, vocabulary)
        named = qbxml.named_tokens(message, vocabulary)
        # The machine-readable half, and the only thing retained: the raw
        # message is never kept on the exception, so nothing downstream can
        # print what the two gates did not pass.
        self.named_elements = tuple(
            token for role, token in named if role == _ELEMENT_ROLE)
        self.named_values = tuple(
            token for role, token in named if role != _ELEMENT_ROLE)
        super().__init__("status %s: %s" % (status_code, self.status_message))


class IteratorIgnored(QBError):
    """QuickBooks answered an iterator request without an iterator, and the
    page is capped: paging on would lose records, so the slice is re-read as
    one plain query."""


def is_parse_error(exc):
    """QuickBooks could not parse the request at this qbXML version."""
    if not isinstance(exc, QBComError) or exc.hresult is None:
        return False
    return (exc.hresult & 0xFFFFFFFF) == PARSE_ERROR_HRESULT


# The known gaps: types a company file may refuse on every run, with the
# status code they refuse with. An error that matches a type AND its status
# code is a known gap -- the state of the file, not a failure of the run.
# Anything else is unexpected and fails the run, which is the whole point of
# the list: a few error entries on every clean run would otherwise make a
# clean run and a run with a genuine new failure indistinguishable by exit
# code.
#
# The codes were measured against a QuickBooks Desktop company file (the
# status code and QuickBooks' own message are quoted; nothing is predicted).
# A gap that stops being a gap because another company file enables the
# feature shows up as an unexpected error or a count mismatch, never as
# silence.
#
#   Currency            3250  multicurrency not enabled in this file
#   UnitOfMeasureSet    3250  unit-of-measure not enabled
#   InventorySite       3250  Advanced Inventory not enabled
#   TransferInventory   3250  same
#   PayrollItemNonWage  3262  needs an Intuit Payroll subscription
#   BarCode             3250  "This feature is not enabled or not available
#                             in this version of QuickBooks." Agrees with
#                             ItemsAndInventoryPreferences.IsBarcodeEnabled
#                             being false.
#   WorkersCompCode     3250  same message. Workers' comp is a payroll
#                             feature.
#   PayrollLastPeriod   3231  "The request has not been processed." Intuit's
#                             annotation says the request exists in no
#                             Desktop locale (see the reasons below).
#   SalesTaxReturn      3231  same message; the request does not exist in
#                             Desktop US (see the reasons below).
#   Lead                3231  same message; cause not established (below).
#
# On 3231 and what it is honest to write here. 3231 is QuickBooks' generic
# "not processed", so unlike 3250 it names no cause. What the evidence does
# establish for Lead: the request reached QuickBooks and was parsed (an
# unknown request name is 0x80040400 at the COM layer), the request is
# schema-valid (LeadListQuery is choice(ListID* | Name* | LeadListFilter)?
# -> IncludeRetElement*, and MaxReturned alone inside LeadListFilter ->
# LeadFilter satisfies it), and QuickBooks did *not* answer 3250 -- the very
# code it uses for "not enabled or not available in this version". So 3231
# here is not the condition QuickBooks reports as 3250, and the schema says
# nothing more: qbxmlops130.xsd and qbxml130.xsd carry no annotation, no
# version marker and no availability note for Lead. Lead answers 3231
# identically at a pinned qbXML 13.0 and at the negotiated 18.0, so the
# version is ruled out as the cause too. The cause is therefore NOT
# established, and the reason below says exactly that rather than inventing
# one. What is left to try is the QuickBooks UI (Customers -> Lead Center:
# absent means an edition limit, empty means state), which is a question
# for the operator, not a guess in this table.
#
# ItemSites and Vehicle are NOT gaps: both answer `done` with 0 records, so
# the query works with the feature off and a non-zero count on another
# company file is data, not a surprise.
#
# The eight requests qbXML 18.0 adds over the 13.0 list were each measured at
# the negotiated 18.0 (`--only <type> --limit 3`). Two are gaps and are in
# the table below; SIX ARE NOT:
#   Paycheck, PayrollLiabilityCheck, PayrollLiabilityAdjustment,
#   PayrollYearToDateAdjustment, PayrollPriorPayment  done, 0 records
#   PayrollItem                                       done, 3 records
#                                                     (capped by --limit 3)
# A `done` with 0 records is a working query over an empty set, so none of
# those five may ever enter this table: if another company file has
# paychecks, a zero has to surface as a count mismatch, not as an excused
# error. The same rule keeps ItemSites and Vehicle out, and a test pins all
# six out by name.
#
# So "payroll cannot be extracted" would be wrong twice over: the payroll
# transaction queries are SUPPORTED at 18.0 and return zero on a file without
# payroll (a measured absence, not an inability), and payroll items are
# extractable -- PayrollItem returns records where PayrollItemWage returns 0
# and PayrollItemNonWage is refused 3262. What is genuinely closed on such a
# file is PayrollItemNonWage (3262), PayrollLastPeriod (3231),
# EmployeeDefault (3231) and Alert (1030).
#
#   EmployeeDefault  3231  "The request has not been processed." Cause not
#                          established, same discipline as the other 3231s.
#   Alert            1030  "This request is not supported by this
#                          implementation." Unlike 3231 it NAMES its cause:
#                          QuickBooks is saying the request processor has no
#                          implementation of it. error_class needs no change
#                          for a new code -- it compares the measured code
#                          with the listed one and enumerates nothing -- and
#                          a test pins that 1030 is a gap for Alert while any
#                          other code for Alert is still unexpected.
KNOWN_GAPS = {
    "Currency": 3250,
    "UnitOfMeasureSet": 3250,
    "InventorySite": 3250,
    "TransferInventory": 3250,
    "PayrollItemNonWage": 3262,
    "BarCode": 3250,
    "WorkersCompCode": 3250,
    "PayrollLastPeriod": 3231,
    "SalesTaxReturn": 3231,
    "Lead": 3231,
    "EmployeeDefault": 3231,
    "Alert": 1030,
    # The requests keep going out every run, one per tax agency for
    # SalesTaxReturnLine, so a gap that stops being one shows as a number.
    "SalesTaxReturnLine": 3231,
    "DataEventRecoveryInfo": 3330,
    "DataEventSubscription": 3330,
    "UIEventSubscription": 3330,
    "UIExtensionSubscription": 3330,
}
# Why each gap is a gap, in one line, for a reader who has only this file.
# A reason here is either a cause the evidence supports or an explicit "not
# established"; it is never a guess dressed as a cause.
#
# Intuit's own per-request documentation ships with the SDK as
# `C:\Program Files\Intuit\IDN\QBSDK18.0\doc\qbxmlops<ver>.xml`, and every
# request element there carries an availability annotation. In
# qbxmlops180.xml, where `QBD` is QuickBooks Desktop (US), `QBCA` / `QBUK` /
# `QBAU` the other Desktop locales and `QBOE` QuickBooks Online Edition:
#   PayrollLastPeriodQueryRq   "not in QBD|QBCA|QBUK|QBAU, v8.0"
#   SalesTaxReturnQueryRq      "not in QBD|QBOE, v8.0"
#   LeadQueryRq                "not in QBOE, v13.0"
#   WorkersCompCodeQueryRq     "not in QBCA|QBUK|QBOE, v7.0"
#   BarCodeQueryRq             "not in QBAU|QBOE, v12.0"
# On a QuickBooks Desktop Enterprise (US) host PayrollLastPeriod is therefore
# not available in ANY Desktop locale and SalesTaxReturn is not available in
# Desktop US -- their 3231 is the request not existing in this product,
# which is a stated cause and not a guess. The payroll subscription is not
# the cause: the request is refused with or without payroll. `Lead`, by
# contrast, IS documented as available in Desktop, so its 3231 stays
# unexplained -- and the annotation rules the edition out as the cause the
# same way the 13.0-vs-18.0 comparison rules out the version.
#
# The eight 18.0 requests are a special case in that documentation: all
# eight are marked `PRIVATE` and are absent from qbxmlops180.xml altogether
# (it lists 102 requests where 17.0's lists 110). Across every doc file the
# SDK ships, all eight are documented in qbxmlops050.xml, qbxmlops070.xml
# and qbxmlops170.xml, so **17.0 is the NEWEST such file, not the only
# one**. Read the 17.0 one; the other two describe much older shapes.
# `PRIVATE` is NOT a usable predictor of a refusal and is deliberately not
# quoted as a cause below: Paycheck and PayrollItem are just as PRIVATE and
# both answered, and PayrollItem returned records.
# The four SubscriptionQuery requests' one reason.
_OWN_SUBSCRIBER_REASON = (
    "QuickBooks answered 3330 to SubscriberID 0 ('Cannot use the value X in "
    "the field Y'; ProGuide Appendix A page 514: 'GUID used in request is "
    "invalid'). ProGuide page 180: the subscriberID 'is a GUID that you must "
    "create for your application. You also use this value whenever you "
    "query or delete subscriptions' -- the lookup key is the subscriber's "
    "OWN GUID, so no value of ours reaches another application's "
    "subscriptions or lost-event times, and this tool never subscribes: "
    "there is no data behind the refusal")
KNOWN_GAP_REASONS = {
    "Currency": "QuickBooks refuses this with 3250 when multicurrency is "
                "not enabled in the company file",
    "UnitOfMeasureSet": "QuickBooks refuses this with 3250 when units of "
                        "measure are not enabled in the company file",
    "InventorySite": "QuickBooks refuses this with 3250 when Advanced "
                     "Inventory is not enabled in the company file",
    "TransferInventory": "QuickBooks refuses this with 3250 when Advanced "
                         "Inventory is not enabled in the company file",
    "PayrollItemNonWage": "QuickBooks refuses this with 3262 when the "
                          "company file has no Intuit Payroll subscription",
    "BarCode": "QuickBooks refuses this with 3250, its own 'feature not "
               "enabled or not available in this version', when barcodes "
               "are not enabled in the company file (IsBarcodeEnabled false)",
    "WorkersCompCode": "a payroll feature: QuickBooks refuses this with "
                       "3250, 'feature not enabled or not available in this "
                       "version', when the company file has no payroll",
    "PayrollLastPeriod": "QuickBooks refuses this with 3231 because the "
                         "request does not exist in QuickBooks Desktop: "
                         "Intuit's own qbxmlops180.xml documents "
                         "PayrollLastPeriodQueryRq as 'not in "
                         "QBD|QBCA|QBUK|QBAU' (Online Edition only), which is "
                         "why it answers 3231 and not the 3262 of the payroll "
                         "subscription wall",
    "SalesTaxReturn": "QuickBooks Desktop US refuses this with 3231 because "
                      "the request does not exist there: Intuit's own "
                      "qbxmlops180.xml documents SalesTaxReturnQueryRq as "
                      "'not in QBD|QBOE', i.e. the CA/UK/AU locales only",
    "Lead": "QuickBooks can refuse this with 3231 ('the request has not been "
            "processed'); cause not established -- it is not the 3250 "
            "'feature not enabled or not available in this version' "
            "QuickBooks uses for a disabled feature such as BarCode, it "
            "answers the same at qbXML 13.0 and 18.0, and Intuit's "
            "qbxmlops180.xml documents LeadQueryRq as available in Desktop "
            "('not in QBOE'), so the edition is ruled out too",
    "EmployeeDefault": "QuickBooks can refuse this with 3231 ('the request "
                       "has not been processed'); cause not established -- "
                       "3231 names none, and unlike PayrollLastPeriod and "
                       "SalesTaxReturn the request carries no availability "
                       "annotation to read, because it is one of the eight "
                       "PRIVATE requests 18.0's own documentation leaves out",
    "Alert": "QuickBooks refuses this with 1030, 'this request is not "
             "supported by this implementation' -- unlike 3231 that names "
             "its own cause: the request processor has no implementation of "
             "AlertQueryRq. It is a PRIVATE request, absent from 18.0's own "
             "documentation, but that is not quoted as the cause: Paycheck "
             "and PayrollItem are equally PRIVATE and both answer",
    "SalesTaxReturnLine": "QuickBooks Desktop US refuses this with 3231 "
                          "because the request does not exist there: "
                          "Intuit's own qbxmlops180.xml annotates "
                          "SalesTaxReturnLineQueryRq 'not in QBD|QBOE, v8.0', "
                          "the same annotation as SalesTaxReturnQueryRq",
    "DataEventRecoveryInfo": _OWN_SUBSCRIBER_REASON,
    "DataEventSubscription": _OWN_SUBSCRIBER_REASON,
    "UIEventSubscription": _OWN_SUBSCRIBER_REASON,
    "UIExtensionSubscription": _OWN_SUBSCRIBER_REASON,
}
# --- retrying a known gap with every other shape the schema allows --------
#
# Every gap type's query group in qbxmlops180.xsd was checked for one thing:
# is there a legal request shape this tool has never sent? For all but one
# the answer is NO, and the reason is the group itself -- it is written next
# to each gap above:
#
#   Currency, UnitOfMeasureSet, PayrollItemNonWage, WorkersCompCode
#       group ListQuery / WorkersCompCodeQuery: choice(ListID+ | FullName+ |
#       <the filter group>)? then IncludeRetElement*. Every branch we do not
#       take NARROWS the answer (named records, a modified-date window, a
#       name filter, ActiveStatus other than All), so the request we send is
#       already the widest the group can express.
#   InventorySite        same shape, minus MaxReturned.
#   TransferInventory    group TxnFilterNoCurrency, same argument; and it is
#                        a sliced transaction target, so it is already sent
#                        both year-sliced and unfiltered.
#   BarCode              group BarCodeQuery is BarCodeValue* only. A value is
#                        a barcode we do not have, and the file that would
#                        tell us is the one refusing the query.
#   PayrollLastPeriod, SalesTaxReturn, AccountTaxLineInfo
#                        their *QueryRqType is an EMPTY sequence with only a
#                        requestID attribute: the bare tag is the only shape
#                        that exists. (Both gap ones are also documented by
#                        Intuit as absent from this product; see the reasons
#                        above.)
#   EmployeeDefault      group EmployeeDefaultQuery is IncludeRetElement*
#                        only, and IncludeRetElement is the one child this
#                        extraction must never send, so there is LITERALLY
#                        ONE legal shape for us. Confirmed in the schema.
#   Alert                group AlertQuery is a required, repeatable OwnerID
#                        and nothing else. OwnerID is GUIDTYPE, pattern
#                        `0|{GUID}`: "0" is the public owner and the only
#                        value that is ours to send; an integrated
#                        application's own alerts sit under that
#                        application's GUID, which we cannot invent. Sending
#                        "0" twice is the same request. So: no variant.
#
# `Lead` is the exception, and the schema says why: group LeadListQuery is
# choice(ListID+ | Name+ | LeadListFilter)? then IncludeRetElement*, with the
# iterator attribute on the request. Two of those shapes were measured --
# the extractor's iterator+MaxReturned 500 with no filter (3231) and the
# spike's iterator+MaxReturned 1 ID-only probe (3231 again) -- and the three
# below were not. They are not expected to change a 3231; they are here
# because `KNOWN_GAP_REASONS["Lead"]` says the cause is NOT ESTABLISHED, and
# the only honest way to leave that sentence standing is to have tried what
# the schema offers.
#
# They are OFF by default and they are a diagnostic, not part of the
# extraction: with them on, a type is read several times over, so the record
# counts duplicate and the run must not be reconciled -- which is why
# --gap-variants is in RESTRICTION_ARGUMENTS. Per entry: slice label, filter
# XML, and the Target fields the variant overrides.
GAP_VARIANTS = {
    "Lead": (
        # The bare tag with no iterator and no MaxReturned. The simplest
        # legal shape there is, and the one shape a real run never sends:
        # Lead declares the iterator, so request_body always pages it.
        ("plain", "", {"iterator": False, "page_size": None}),
        # The LeadListFilter branch of the choice, taken with the widest
        # window the element type allows, so it selects the branch without
        # narrowing the answer.
        #
        # The label has no hyphen: a slice label becomes a key of
        # `manifest.types.<Type>.slices` and those keys are
        # `[A-Za-z0-9_]{1,60}` (see slice_label).
        ("modified_window",
         filter_element("FromModifiedDate", "1970-01-01")
         + filter_element("ToModifiedDate", "2099-12-31"), {}),
        # The name-filter branch, taken EMPTY: FromName and ToName are both
        # minOccurs="0", so <NameRangeFilter/> is legal and names nothing --
        # a different shape that is not a narrower question.
        ("namerange", filter_element("NameRangeFilter"), {}),
    ),
}

# The AssignToObject enumeration of group DataExtDefQuery, complete and in
# the schema's own order (qbxml180.xsd, element AssignToObject: 29 values).
DATAEXT_ASSIGN_TO_OBJECTS = (
    "Account", "ARRefundCreditCard", "Bill", "BillPaymentCheck",
    "BillPaymentCreditCard", "BuildAssembly", "Charge", "Check", "Company",
    "CreditCardCharge", "CreditCardCredit", "CreditMemo", "Customer",
    "Deposit", "Employee", "Estimate", "InventoryAdjustment", "Invoice",
    "Item", "ItemReceipt", "JournalEntry", "OtherName", "PurchaseOrder",
    "ReceivePayment", "SalesOrder", "SalesReceipt", "SalesTaxPaymentCheck",
    "Vendor", "VendorCredit",
)

# Shapes that are ALWAYS part of a type's plan, beside its `all` slice --
# unlike GAP_VARIANTS, which are a diagnostic behind a flag. Same per-entry
# form: slice label, filter XML, the Target fields the slice overrides.
#
# DataExtDef `assigned`: group DataExtDefQuery is
# choice(OwnerID* | AssignToObject*). The `all` slice takes the OwnerID
# branch with `0`, which names the public owner only, so a private
# application's definitions could never reach the records and the owners the
# rest of the run asks for (`dataext_owner_ids`) would always be `0` alone.
# The AssignToObject branch selects by the object a definition is assigned
# to, every value of it at once, and names no owner. A definition both
# branches return is in the records twice; that is accepted (a duplicate is
# data, a missing definition is not).
SLICE_VARIANTS = {
    "DataExtDef": (
        ("assigned", "".join(filter_element("AssignToObject", value)
                             for value in DATAEXT_ASSIGN_TO_OBJECTS),
         {"owner_id": False}),
    ),
}

ERROR_CLASSES = ("known_gap", "unexpected")
# The report statuses that get their own count on the summary line, in the
# order they are printed. "refused" is QuickBooks' answer; "skipped" is our
# own non-answer, and counting it in no class at all would let a run that
# sent no report at all print "0 refused reports" and exit 0.
#
# "error" is here for the same reason: `run_reports` writes more statuses
# than `done`, refused and skipped, so a report that broke the session would
# be counted nowhere and an operator computing
# `done = total - refused - skipped` would read it as done. The reachable
# path is QuickBooks dying and being reopened on another company file during
# the report phase: `_read_report` -> `holder.session()` raises
# `CompanyFileChanged`, which is a `QBError`, which `run_reports`'
# per-report handler catches. The exit code is right there (a report error
# is also an `unexpected` error entry, so exit 1), but the printed line has
# to account for every report as well.
#
# "split": a slice QuickBooks answered with a parse error or a size/memory
# status is re-asked in finer grains, and the slice that was split is
# neither read nor broken -- its sub-slices carry the data under their own
# keys. Counting it as `done` would claim a response that never arrived, and
# counting it as `error` would fail a run whose data is complete.
#
# Every status the report phase can write must be `done` or a key here, and
# that is enforced where a status is STORED rather than read out of the
# source: `report_status()` refuses anything else, so a status introduced
# through a variable, a constant or an f-string cannot slip past. This table
# stays the single point of change.
REPORT_CLASSES = {"refused": "refused_reports", "skipped": "skipped_reports",
                  "error": "errored_reports", "split": "split_reports"}
# `done` plus the classes above: every status a report entry may carry.
# Derived, so the two can never disagree.
REPORT_STATUSES = ("done",) + tuple(REPORT_CLASSES)
_REPORT_CLASS_SUFFIX = "_reports"
# The classification's own manifest schema, derived from the two tables
# rather than written out in MANIFEST_SCHEMA: a class the table has and the
# schema lacks is a manifest the run cannot write at all, and the run finds
# that out after reading every report.
MANIFEST_SCHEMA["error_classes"] = dict(
    {name: SCALAR for name in ERROR_CLASSES},
    **{key: SCALAR for key in REPORT_CLASSES.values()})


def report_status(status):
    """One report entry's status, checked against REPORT_STATUSES.

    Every place that stores a status goes through here, which is what makes
    the summary line's exhaustiveness a property of the code rather than of a
    test that reads the code: an unaccounted status raises on the spot instead
    of being written into the manifest and counted nowhere.
    """
    if status not in REPORT_STATUSES:
        raise ValueError(
            "not a report status: %s -- every status must be `done` or a key "
            "of REPORT_CLASSES, which is what makes the summary line account "
            "for every report entry" % str(status)[:40])
    return status


# The status a split parent carries, through the same checker every
# other status goes through: the resume path compares a recorded line against
# it, and that comparison must not be able to drift from REPORT_CLASSES.
_SPLIT_STATUS = report_status("split")
# Both through `report_status`, so a status spelled here is one the phase can
# really store.
_REFUSED_STATUS = report_status("refused")
# --- the report phase: the request cap, the sidecar and the split trigger --
#
# The hard cap on the report phase: a generic runaway ceiling, the same for
# every company file. The upper bound of a legitimate full run has FOUR
# components (the plan at its largest, the column probe's worst case, the
# non-grid reports with their budget requests, and the fiscal-year
# verification), and `report_plan_size()` is the authority on all of them
# (`preflight_refusal()` names every one, so the operator cannot read a total
# that silently omits some). For a grid of a few decades of fiscal years that
# bound is roughly 7,500 requests before any sub-slicing; sub-slicing at its
# worst (every monthly slice split down to the week) can roughly double it.
# 14,500 leaves room for that and still stops a split or retry loop. A
# company file with a longer history can need more: the pre-flight refuses
# before the first request and `--max-requests` raises the cap.
# The cap is per invocation: a resumed run starts counting again, because what
# the cap guards against is a split or retry loop inside one run, not the
# total work a company file needs.
DEFAULT_MAX_REQUESTS = 14500
# `report_plan.grid.first_month_source` when the Company record could not be
# read and the first month is `report_requests.FIRST_MONTH_FISCAL_YEAR_ASSUMED`
# (the other value is `company_record`).
ASSUMED_FIRST_MONTH_SOURCE = "assumed_default"
REQUEST_CAP_REASON = "request_cap_reached"
# The keys of `report_plan.probe` that each mean "this type's accepted
# column set was not measured to the end". The table is the single point of
# change: a fourth way for the probe to stop short reaches the exit code by
# being named here and nowhere else.
#
# `no_rows` is deliberately NOT here: a zero-row answer still declares its
# columns, so the declared-set rule measured the set; only the value guard
# had nothing to check, and every slice's own check is the guard.
#
# `converged_empty`: the convergence kept NO column of a non-empty candidate
# set -- every set it asked broke -- so nothing was measured to map, and the
# type would go out in the default layout with exit 0. (A layout with no
# `Blank` is the measured exception, `no_blank`.)
#
# `required_broken`: a column the completeness proofs read
# (`crosscheck.READ_COLUMNS`) that QuickBooks accepted and that did not map
# even with the proof columns alone. On the Rock Castle sample the probe
# dropped TxnID from Journal and GeneralLedger silently and no proof could
# run; such a type is unmeasured by name.
UNMEASURED_COLUMN_KEYS = ("bounded", "not_independent", "failed",
                          "converged_empty", "required_broken")
COLUMNS_UNMEASURED_REASON = "columns_unmeasured"
# An unrestricted run whose report plan planned nothing. See
# UNVERIFIED_REASONS for why `every_report_skipped` cannot see it.
EMPTY_REPORT_PLAN_REASON = "empty_report_plan"
# A resume whose column probe measured a different accepted set than the one
# the stored slices carry. Such a slice is re-asked with this invocation's
# set (`ReportPhase.recorded`), so the reason stands only for slices whose
# re-ask did not happen or finish, and the next `--reports-only` re-asks
# them.
COLUMNS_CHANGED_REASON = "columns_changed_on_resume"
# Every probed report type came back with an EMPTY accepted column set: every
# slice would be sent with no `IncludeColumn` child. Each individual probe can
# still "complete" -- `bounded` is recorded per type -- so nothing per type
# asks whether the probe as a whole measured anything at all. A whole-plan
# outcome of "QuickBooks accepts no column anywhere" is not a measurement of
# the report types; it is a broken probe, and the one honest place to say so
# is the exit code.
COLUMNS_ALL_EMPTY_REASON = "columns_all_empty"

# The per-slice report evidence: one JSON object per line, appended as each
# slice finishes, never rewritten. It is the AUTHORITY on what is done -- a
# resume reads it, not the manifest -- and it is the evidence, because
# `manifest.json` carries one aggregate per report type where the plan has
# thousands of slices. Nothing is summarised away: every slice's own status,
# status code, row and column counts and raw-page sha256 are on its own line.
REPORT_SIDECAR_NAME = "report-slices.ndjson"
# The cross-checks' own evidence file, inside the extract root: one line per
# finding, carrying the identifiers (a `TxnID`, an account name) that a human
# needs to chase one and that may never reach stdout, `manifest.json` or this
# repository. See `Store.write_crosscheck_findings`.
CROSSCHECK_FINDINGS_NAME = "crosscheck-findings.ndjson"
# R5's column-probe results, one JSON object per line, appended the moment a
# type's probe finishes and never rewritten -- the durable record of a
# MEASUREMENT, where `manifest.json` is rewritten by every invocation and so
# describes only the last one. Without it a repair invocation that probes
# every type again could lose a finished set: if QuickBooks crashes on the
# re-probe the type falls back to the default layout, the responses already
# stored with the converged columns are asked again and overwritten, and the
# column names are nowhere in the root. A later invocation therefore takes
# each type's set from here (`Extractor._recorded_probes` / `_reuse_probe`)
# and sends no probe for it.
PROBE_RECORD_NAME = "report-probe.ndjson"
# The probe result of one type, as `Extractor._probe_columns` builds it; the
# same keys `report_aggregates` copies into `manifest.json -> report_types`.
_PROBE_MEASURED = {
    "accepted_columns": ("list", SCALAR), "columns": SCALAR,
    "bounded": SCALAR, "independent": SCALAR, "requests": SCALAR,
    "failed": SCALAR,
    "refused_codes": ("list", SCALAR), "refused_columns": ("list", SCALAR),
    "refused_elements": ("list", SCALAR),
    "refused_messages": ("list", SCALAR),
    "excluded_columns": ("list", SCALAR), "excluded_reason": SCALAR,
    "feature_gap": SCALAR, "integrity": SCALAR, "value_checked": SCALAR,
    "broken_columns": ("list", SCALAR), "probe_period": ("list", SCALAR),
    "confirmation_period": ("list", SCALAR), "confirmed": SCALAR,
    "required_broken": ("list", SCALAR),
    "trace": ("list", {"requested": SCALAR, "declared": SCALAR,
                       "rows": SCALAR, "integral": SCALAR,
                       "missing": ("list", SCALAR),
                       "clashing": ("list", SCALAR),
                       "refused": SCALAR}),
    "not_offered": ("list", SCALAR), "empties_report": ("list", SCALAR),
}
# One line of `PROBE_RECORD_NAME`. `conditions` is what makes the set
# reusable (`probe_conditions`); `source` says whether this invocation's
# probe measured it or it was read back from an older root's manifest.
_PROBE_RECORD = {
    "type": SCALAR, "source": SCALAR, "recorded_at": SCALAR,
    "conditions": {"candidates": SCALAR, "excluded": ("list", SCALAR),
                   "company": SCALAR,
                   # Only on an event-dated type's record, which is what
                   # makes a set measured before the axis changed (on empty
                   # `ReportPeriod` answers) not reusable for it.
                   "date_axis": SCALAR,
                   # Only on a type with measured column refusals.
                   "refused": ("list", SCALAR)},
    "measured": _PROBE_MEASURED,
    # A re-probe's result that did NOT replace the recorded set (it failed to
    # finish, or came back empty): kept as evidence, never picked as the
    # type's set.
    "kept_recorded": SCALAR,
}
PROBE_RECORD_SOURCES = ("probe", "manifest")
# How a reused set reached this invocation (`report_types.<T>.columns_reused`).
PROBE_REUSED_SOURCES = ("record", "manifest")
# The probe-dict keys a reused set carries and a manifest stores under
# another name (`report_aggregates`): read back from an older manifest.
_MANIFEST_PROBE_FIELDS = (
    ("accepted_columns", "accepted_columns"), ("bounded", "columns_bounded"),
    ("independent", "columns_independent"), ("requests", "probe_requests"),
    ("refused_codes", "refused_codes"), ("refused_columns", "refused_columns"),
    ("refused_elements", "refused_elements"),
    ("refused_messages", "refused_messages"),
    ("excluded_columns", "excluded_columns"),
    ("excluded_reason", "excluded_reason"),
    ("feature_gap", "columns_feature_gap"),
    ("integrity", "columns_integrity"),
    ("value_checked", "columns_value_checked"),
    ("broken_columns", "columns_broken"), ("probe_period", "probe_period"),
    ("confirmation_period", "confirmation_period"),
    ("confirmed", "columns_confirmed"),
    ("required_broken", "columns_required_broken"),
    ("trace", "probe_trace"), ("not_offered", "columns_not_offered"),
    ("empties_report", "columns_empties_report"),
)
# A stored response is never replaced by one of another
# shape. The shape is the `IncludeColumn` count (the one the sidecar line
# carries); a slice re-asked with another count than the response its
# canonical file `reports/<key>.json` holds is stored as
# `reports/<key>.c<count>.json` (raw `raw/reports/<key>.c<count>-page-*`),
# and the new sidecar line's `json.file` says which file answers the slice.
# `.` never occurs in a report key (`_SIDECAR_KEY_RE`), so no shape name can
# be another slice's canonical name.
SHAPE_NAME_FORMAT = "%s.c%d"
# The same, for a response whose window was the modified-date filter
# (`reports.DATE_AXIS_MODIFIED`): `<key>.c<count>m`. The axis is part of the
# shape, so an AuditTrail file `<key>.json` stored by an older version (asked
# with `ReportPeriod`, answered over today: empty) is never overwritten by
# the answer to the request this code sends -- the new one lands beside it.
MODIFIED_SHAPE_NAME_FORMAT = "%s.c%dm"


def report_shape(columns, axis):
    """What makes one stored response another's shape: the `IncludeColumn`
    count and the date axis the request filtered on (None = the transaction
    date, which every older line is)."""
    return (columns, axis if axis == reports.DATE_AXIS_MODIFIED else None)


def shape_name(key, columns, axis):
    """The file a response of another shape than the canonical one goes to."""
    return ((MODIFIED_SHAPE_NAME_FORMAT if axis == reports.DATE_AXIS_MODIFIED
             else SHAPE_NAME_FORMAT) % (key, columns))
_REPORT_FILE_RE = re.compile(r"\Areports/[A-Za-z0-9_.-]{1,80}\.json\Z")


def probe_digest(values):
    """sha256 over a sequence of schema names, one per line."""
    return hashlib.sha256("\n".join(str(value) for value in values)
                          .encode("utf-8")).hexdigest()


def probe_conditions(excluded, company_file):
    """What a recorded column set was measured UNDER, and what makes it
    reusable: the same company file (its normalised path, hashed -- the
    path itself is already in `manifest.json -> arguments`), the same
    candidate list (the vendored 75 `IncludeColumn` values, in order) and
    the same documented-capability exclusions (ProGuide pp.113-114). A
    change of any of them is a different measurement question."""
    key = company_file_key(company_file) if company_file else ""
    return {"candidates": probe_digest(report_requests.column_candidates()),
            "excluded": sorted(excluded),
            "company": probe_digest([key]) if key else ""}


def types_with_data_rows(slices):
    """The report types the root holds an answered slice with at least one
    `DataRow` for -- "this type's requests return rows" -- read from the
    sidecar's own `data_rows`, never from a stored response."""
    out = set()
    for line in slices.values():
        count = line.get("data_rows")
        if (line.get("status") != _SPLIT_STATUS
                and isinstance(count, int) and not isinstance(count, bool)
                and count > 0 and isinstance(line.get("type"), str)):
            out.add(line["type"])
    return out


def type_probe_conditions(conditions, report_type):
    """`conditions` for one TYPE: an event-dated
    report's recorded column set also carries the date axis it was measured
    on, so the AuditTrail's set measured while the request still carried
    `ReportPeriod` -- QuickBooks ignored it and answered empty, so no column
    was ever checked against a real row -- is not reusable once the request
    filters on the modified date: the type is probed again on real rows
    (and the recorded set stands if that probe fails, like any re-probe).
    Every other type's conditions are exactly `conditions`, so no other
    recorded set is disturbed."""
    axis = reports.date_axis(report_type)
    out = dict(conditions, date_axis=axis) if axis else conditions
    # The columns measured as refused for this type are part of the
    # question the set answers; a set recorded before they were known (it
    # may carry one) is not reusable, and the key is only there for a type
    # that has refusals, so no other recorded set is disturbed.
    refused = sorted(reports.measured_column_refusals(report_type))
    return dict(out, refused=refused) if refused else out


def standing_set(measured, report_type):
    """`measured` (a recorded finished probe result) as it stands for
    `report_type` now: the recorded accepted set MINUS the columns
    QuickBooks was measured to refuse for the type, which are recorded as
    excluded with their reason. The recorded set of the AuditTrail was
    measured on empty answers (no row to refuse a column on) and carries
    both; a re-probe that fails must never fall back to a set that includes
    a measured-refused column. Returned unchanged when nothing is left out."""
    refused = reports.measured_column_refusals(report_type)
    accepted = list(measured.get("accepted_columns") or ())
    left_out = [column for column in accepted if column in refused]
    if not left_out:
        return measured
    kept = [column for column in accepted if column not in refused]
    excluded = list(measured.get("excluded_columns") or ())
    excluded += [column for column in refused if column not in excluded]
    out = dict(measured)
    out["accepted_columns"] = kept
    out["columns"] = len(kept)
    out["excluded_columns"] = excluded
    out["excluded_reason"] = report_requests.join_reasons(
        measured.get("excluded_reason"),
        report_requests.refusal_reason_line(refused))
    return out


def probe_unfinished_reason(measured):
    """None for a FINISHED probe result, else which of
    `UNMEASURED_COLUMN_KEYS` applies to it (`failed`, `bounded`,
    `not_independent`, `converged_empty`, `required_broken`)."""
    if not isinstance(measured, dict) or measured.get("failed"):
        return "failed"
    accepted = measured.get("accepted_columns")
    if not isinstance(accepted, list):
        return "failed"
    if measured.get("bounded"):
        return "bounded"
    if measured.get("independent") is False:
        return "not_independent"
    if measured.get("integrity") == "converged" and not accepted:
        return "converged_empty"
    if measured.get("required_broken"):
        return "required_broken"
    return None


def probe_finished(measured):
    """True when a probe result is a FINISHED measurement: none of
    `UNMEASURED_COLUMN_KEYS` applies to it. Only such a set is reused, and
    only such a set stands against a later re-probe that fails -- by
    raising or by finishing unfinished."""
    return probe_unfinished_reason(measured) is None


def sanitized_probe_record(entry):
    """One `PROBE_RECORD_NAME` line read back, or None.

    Schema-checked like a sidecar line, and narrowed: the type must be one
    the probe covers and every accepted column one of the candidates, so a
    hand-edited line cannot make a request carry a name the schema does not
    define."""
    if not isinstance(entry, dict):
        return None
    try:
        spike._check(entry, _PROBE_RECORD, "probe_record")
    except SchemaError:
        return None
    name = entry.get("type")
    measured = entry.get("measured")
    if (not isinstance(name, str) or not _REPORT_TYPE_RE.match(name)
            or entry.get("source") not in PROBE_RECORD_SOURCES
            or not isinstance(measured, dict)
            or not isinstance(entry.get("conditions"), dict)):
        return None
    candidates = set(report_requests.column_candidates())
    accepted = measured.get("accepted_columns")
    if (not isinstance(accepted, list)
            or not all(isinstance(column, str) and column in candidates
                       for column in accepted)
            or len(set(accepted)) != len(accepted)):
        return None
    return entry
# At most this many findings are written. 95,000 identifiers would be a file
# nobody opens, and the counts in `manifest.json` are the complete fact; the
# cut is recorded (`findings.truncated`) rather than silent.
CROSSCHECK_FINDINGS_LIMIT = 5000
# The two report types the cross-checks read. Both are values of the
# vendored report-type enumerations (`GeneralDetailReportType` and
# `GeneralSummaryReportType`), which the suite asserts -- a renamed or
# withdrawn type must fail by name rather than make the cross-check find
# nothing. `AuditTrail` is deliberately NOT here: it carries superseded
# versions of the same `TxnID`, so its rows are not one coherent entry;
# the Cash-basis Journal is excluded inside
# `crosscheck.JournalCrossCheck` for the reason stated there.
JOURNAL_REPORT_TYPE = crosscheck.JOURNAL_REPORT_TYPE
TRIAL_BALANCE_REPORT_TYPE = "TrialBalance"
# R2-Cash's detail side: the Cash-basis GeneralLedger.
CASH_LEDGER_REPORT_TYPE = crosscheck.CASH_LEDGER_REPORT_TYPE
# The child whose two values (Posting, NonPosting) would classify postings.
# QuickBooks refuses it for the `Journal` report type (3151), so it is never
# sent and the posting classification cannot be obtained this way -- see
# `crosscheck.POSTING_NOT_APPLICABLE`.
POSTING_CHILD = "ReportPostingStatusFilter"
# `--retry-refused`: the measured refusal codes a stored slice may be re-asked
# for. Read off `reports.REFUSAL_CODE_CLASSES`, which classifies a code by the
# message QuickBooks returns with it, so this is not a second judgement: a
# 3151/3152 says the request we built was wrong, and once the plan stops
# building it that way the slice is worth asking again. A 3250 says the
# company file does not have the feature, and re-asking it could only
# reproduce the same answer -- it stays a known gap.
RETRY_REFUSED_CODES = reports.OUR_REQUEST_CODES
# The gate over per-type child validity (`reports.child_validity_coverage`):
# a plan that still sends a (type, child) pair QuickBooks measured as refused
# is a plan sending a request we know is invalid.
CHILD_VALIDITY_REASON = "child_validity_violated"
# Report types the plan does NOT send because Intuit documents a child as
# Required for them that this plan cannot supply (`reports.
# required_child_needs`: ProGuide Table 9-12's entity filter, Table 9-14's
# account filter). They are neither refused nor skipped, so without this
# reason an unrestricted run that extracted none of them would end on
# `0 skipped reports` and exit 0 -- "mistaken for done". Requests that
# supply the child (one per entity / account) would make this reason moot.
HELD_BACK_REASON = "report_types_held_back"
# A report slice still REFUSED at the end of the run for a reason that is
# OURS -- a request we built that QuickBooks would not take. See
# `unverified_claims` for why such a refusal fails the run.
OUR_REFUSAL_REASON = "refused_by_our_request"
# Its sibling: a slice still refused with a code `reports.
# REFUSAL_CODE_CLASSES` does not classify at all. Nobody has read that code's
# message, so calling it the company file's state would be the predicted
# status code this tool never makes -- the record side's rule, where an
# error that is not a measured `KNOWN_GAPS` pair is `unexpected` and fails
# the run until somebody measures it.
UNCLASSIFIED_REFUSAL_REASON = "refused_unclassified"
# A report slice whose latest line in the sidecar is still `error`. Inside
# one invocation an error is also an error entry and fails the run anyway;
# across invocations it would not -- a resume skips the line and records no
# entry -- so a root whose died, unsplittable slice had used its one re-ask
# would exit 0 while that slice's figures were never read.
REPORT_ERRORED_REASON = "report_slices_errored"
# A point-in-time slice (an as-of aging, a balance) still standing `split`,
# i.e. divided by period by an older version of this tool. Its children
# answered other dates' positions and count for nothing
# (`superseded_sub_slice`), so its own figure was never read. The next
# `--resume` / `--reports-only` asks it again whole, once.
POSITION_SPLIT_REASON = "position_split_unanswered"
# The refusal classes that are ours (`our_request` 3151/3152,
# `missing_required` 3150) and the one that is a fact about the COMPANY FILE
# (`feature_gap` 3250/3262), which stays a recorded fact and fails nothing.
OUR_REFUSAL_CLASSES = ("our_request", "missing_required")
FILE_STATE_REFUSAL_CLASS = "feature_gap"


def refusal_kind(code, report_type=None, sent=None):
    """"ours", "unclassified", "file_state" or "documented" for one refusal.

    "documented" is a code of class `documented_conflict` (3153) on a
    request whose own children (`sent`, the sidecar's `child=value` list)
    contradict a rule Intuit documents for `report_type` (ProGuide page
    106, `reports.documented_conflict_of`). The same code anywhere else --
    or with no request to read -- is unclassified: nobody has read why."""
    if not isinstance(code, int) or isinstance(code, bool):
        return "unclassified"
    kind = reports.refusal_code_class(code)
    if kind in OUR_REFUSAL_CLASSES:
        return "ours"
    if kind == FILE_STATE_REFUSAL_CLASS:
        return "file_state"
    if (kind == reports.DOCUMENTED_CONFLICT_CLASS
            and reports.documented_conflict_of(report_type, sent)):
        return "documented"
    return "unclassified"
# Why the posting classification is unavailable, as `crosscheck` spells it.
# Named here so a typo is an import-time failure rather than a ValueError in
# the middle of the reconciliation.
_POSTING_REFUSED_REASON = "posting_filter_refused"
# How often the manifest is rewritten during the report phase, and it is
# recorded in the manifest itself. The record path rewrites the whole manifest
# per slice, which is quadratic over thousands of report slices; here the
# per-slice durability is the sidecar's append (one line, flushed and
# fsynced) and the manifest is bookkeeping derived from it, so it can lag by
# up to N slices without losing anything.
REPORT_MANIFEST_EVERY = 50

# What splits a slice: a refusal, a bad column or any other status is an
# error entry or a recorded refusal and never splits a slice. Two things
# qualify here, besides the two session reasons at SPLIT_REASONS below (a
# session that dies during the slice's request, or a crash seen while it was
# in flight):
#
#   * a parse error (`is_parse_error`), which is what QuickBooks answers when
#     it cannot build the response at all;
#   * a status that NAMES a size or memory limit.
#
# The second one is deliberately not a list of predicted status codes. This
# tool does not predict what a status code means (KNOWN_GAPS and
# REPORT_REFUSALS are measured, never predicted), so `SIZE_LIMIT_STATUS_CODES`
# stays EMPTY until a code is measured and the trigger reads QuickBooks' own
# words instead, through the pattern below. Matching the already-redacted
# message is safe: `qbxml._message` replaces quoted spans (where names, ids
# and values sit) and leaves QuickBooks' own prose, so a word like "memory"
# survives and a company's name cannot be what matched. A measured code goes
# into the table with its evidence named, exactly like a known gap.
SIZE_LIMIT_STATUS_CODES = {}
SIZE_LIMIT_MESSAGE_RE = re.compile(
    r"out of memory|not enough memory|insufficient memory|memory to "
    r"(?:complete|process)|too (?:large|many rows|much data)|"
    r"size limit|maximum size", re.IGNORECASE)
# Why a slice was split, for the record. A split is never silent: the reason
# is on the parent's own sidecar line.
#
# The table is the single point of change, and it is enforced the way
# REPORT_CLASSES is: `split_reason_of()` refuses anything else where a
# reason is WRITTEN, and the names below are unpacked into the constants
# `split_reason()` returns -- so a typo'd or new reason is a NameError at
# import or a refusal at the write, never a value written into the sidecar
# and counted nowhere.
#
# The last two exist because a QuickBooks CRASH (`Unrecoverable Error 30674
# 10300`, seen on a monthly `GeneralLedger` and on whole-range detail
# reports) is neither a parse error nor a status that names a size -- it is
# a session that dies. Resending the slice identically to a reopened session
# would crash QuickBooks again with the same request, so:
#
#   * `session_died`: the session died while THIS request was out
#     (`SessionDied`, raised after the reopen), so it is re-asked one rung
#     smaller -- the same ladder -- and never identically;
#   * `in_flight`: a previous invocation ended while this request was out
#     (`IN_FLIGHT_NAME`), which is what a crash looks like from the next
#     run, because the blocked call never returns until somebody kills the
#     process. Same rule.
#
# A session that was ALREADY dead before the request went out is neither:
# that request never ran on a live QuickBooks, and asking it again is safe
# (see `Extractor._planned_attempts`).
SPLIT_REASONS = ("parse_error", "size_status", "size_message",
                 "session_died", "in_flight")
(SPLIT_PARSE_ERROR, SPLIT_SIZE_STATUS, SPLIT_SIZE_MESSAGE,
 SPLIT_SESSION_DIED, SPLIT_IN_FLIGHT) = SPLIT_REASONS


def _died_line(line):
    """True for an `error` line whose request died with the session (or was
    in flight at a crash): the line `Extractor._died_reask` limits to one
    more ask."""
    return (line.get("status") == report_status("error")
            and line.get("split_reason") in (SPLIT_SESSION_DIED,
                                             SPLIT_IN_FLIGHT))


def _position_split(line):
    """True for a `split` parent of a POSITION: only an older version of this
    tool wrote one, because a position is never divided by period
    (`report_requests.can_sub_slice`). Its children answered other dates'
    positions, so the parent itself is still unanswered."""
    return (line.get("status") == _SPLIT_STATUS
            and reports.is_position(line.get("type"), line.get("scheme")))


def superseded_sub_slice(line):
    """True for a sidecar line that is a period child of a POSITION: a split
    of a point-in-time slice written by an older version of this tool. It is
    not its parent's answer -- the parent is re-asked whole
    (`_position_split`) -- so no aggregate counts it and no cross-check reads
    its figures; the line and its stored report stay in the root as the
    evidence of what was asked. Every child carries its parent's type and
    scheme, so the line alone decides it."""
    return (bool(line.get("split_of"))
            and reports.is_position(line.get("type"), line.get("scheme")))


def split_reason_of(reason):
    """One sidecar line's `split_reason`, checked against SPLIT_REASONS.

    None is a value: most lines carry no reason, because most slices were not
    split. Anything else must be in the table -- the same guarantee
    `report_status()` gives the status beside it, in the same place.
    """
    if reason is not None and reason not in SPLIT_REASONS:
        raise SchemaError(
            "not a split reason: %s -- every reason must be in SPLIT_REASONS, "
            "which is what makes a split's cause countable" % str(reason)[:40])
    return reason


def split_reason(exc):
    """Why this failure means "ask again in finer grains", or None.

    None is the answer for every refusal, every bad column and every other
    status: those are error entries or recorded refusals, and splitting on
    them would turn one recorded fact into dozens of identical ones. A dead
    session answers None too, as it arrives from COM; only the runner's own
    `SessionDied` (raised after it reopened the session, when the request was
    out as the session died) and `InterruptedInFlight` split.
    """
    if is_parse_error(exc):
        return SPLIT_PARSE_ERROR
    if isinstance(exc, SessionDied):
        return SPLIT_SESSION_DIED
    if isinstance(exc, InterruptedInFlight):
        return SPLIT_IN_FLIGHT
    if isinstance(exc, QBStatus):
        if exc.status_code in SIZE_LIMIT_STATUS_CODES:
            return SPLIT_SIZE_STATUS
        if SIZE_LIMIT_MESSAGE_RE.search(exc.status_message or ""):
            return SPLIT_SIZE_MESSAGE
    return None


# Why an unrestricted run is a failure, in words the operator can act on.
# Keys only reach the Printer through this table, so the line stays as
# free-text-proof as every other line (see Printer).
# See `records_without_content`.
RECORDS_EMPTY_REASON = "records_without_content"
# A report slice answered `done` with no `DataRow` over a window in
# which the run's own records say the report has rows (`report_emptiness`).
REPORT_EMPTY_REASON = "report_empty_where_records_exist"
# A slice on the same basis whose data rows cannot be
# counted at all (no `data_rows`, stored response unreadable) where the
# records say it owed rows: not verified, so it fails too, named apart.
REPORT_UNCOUNTABLE_REASON = "report_rows_uncountable_where_records_exist"
# An event-dated report's response named another
# window than the request's (QuickBooks did not honour the filter), or a
# subtitle we cannot read (`report_filter_checks`).
REPORT_FILTER_REASON = "report_filter_not_honoured"
REPORT_FILTER_UNREADABLE_REASON = "report_filter_subtitle_unreadable"
# Why the records say a report has rows, as the reports-empty lines
# spell it (`report_emptiness`).
EMPTINESS_BASIS_WORDS = {
    "records_changed": "transactions created or modified in the period",
    "records_dated": "transactions dated in the period",
}
# Why a type of empty records is not proven read elsewhere
# (`empty_shell_proof`); the only text the printer may add to its line.
EMPTY_SHELL_WHY = {
    "partly_empty": "only some of its records are empty shells",
    "journal_not_run": "R3 (the Journal check) did not run",
    "txn_rows_short": "its TxnIDs in TransactionQuery's rows do not equal "
                      "its records",
    "not_in_journal": "a TxnID is not matched in the Journal",
}
UNVERIFIED_REASONS = {
    "nothing_reconciled": "no type was compared against a spike baseline "
                          "(missing, unreadable, or nothing in it counted)",
    "every_report_skipped": "every report was skipped, so not one of "
                            "QuickBooks' own figures was read",
    # The third absence, and the one `every_report_skipped` is structurally
    # blind to. "Every report skipped" counts report ENTRIES, so a plan that
    # planned *nothing* has no entries to count and the gate is vacuously
    # satisfied -- zero reading as agreement, the one shape this whole run is
    # organised against. It is reachable without a single error: a baseline
    # that parses and carries counts but not one transaction date gives no
    # grid (`report_calendar` -> None), so the phase sends none of the
    # planned grid reports while the few others still answer and keep
    # `every_report_skipped` quiet -- a multi-hour unrestricted run that
    # asked for none of QuickBooks' own figures over the fiscal-year grid,
    # exiting 0. A printed line tells the operator at second zero, but a line
    # read once is not a gate.
    EMPTY_REPORT_PLAN_REASON:
        "the report plan planned nothing, so not one of QuickBooks' own "
        "figures over the fiscal-year grid was asked for",
    # The fiscal-year naming convention (a fiscal year is named by the
    # calendar year it STARTS in) is a convention, not a measurement, and
    # getting it wrong shifts every per-FY and as-of request by a year while
    # every response still looks perfectly well formed. So it is verified
    # against QuickBooks' own report subtitle
    # (`report_requests.verify_fiscal_year`), and a failure stops the plan
    # instead of falling back to January: `report_requests.plan` refuses to
    # plan, the reason is recorded here, and the run exits non-zero.
    report_requests.UNVERIFIED_REASON:
        "the fiscal-year convention was not confirmed against QuickBooks' "
        "own report subtitle, so no per-fiscal-year figure was asked for",
    # The report phase stopped at --max-requests, so the plan is
    # incomplete and the reports that were never sent are not refusals: they
    # were not asked for. Recomputed from the manifest's own counter rather
    # than trusted as a stored key, and it survives the
    # restriction exemption below, because a run that stopped early asked an
    # incomplete question whether or not it claimed completeness.
    REQUEST_CAP_REASON: "the report phase stopped at --max-requests, so the "
                        "report plan was not finished",
    OUR_REFUSAL_REASON:
        "at least one report slice is still REFUSED for a request of ours "
        "(3150/3151/3152) after the run's "
        "own self-correction, so its figures were never read (the types are "
        "on the refused line)",
    REPORT_ERRORED_REASON:
        "at least one report slice still stands as an error in the sidecar "
        "(a previous invocation's, which a resume does not ask again unless "
        "its session died -- and then only once), so its figures were never "
        "read",
    POSITION_SPLIT_REASON:
        "at least one point-in-time report slice (an as-of aging or "
        "inventory figure, a balance) stands split into period children by "
        "an earlier version of this tool; those children are other dates' "
        "positions, so its own figure was never read (re-ask it with "
        "--reports-only)",
    UNCLASSIFIED_REFUSAL_REASON:
        "at least one report slice is still REFUSED with a status code "
        "nobody has classified (reports.REFUSAL_CODE_CLASSES), so its "
        "figures were never read and nothing says the company file is why "
        "(the types are on the refused line)",
    HELD_BACK_REASON:
        "at least one report type was not sent at all, because Intuit "
        "documents a child as Required for it that this plan does not "
        "supply (the types and their children are on the held-back line)",
    # The R5 probe measures the accepted `IncludeColumn` set per type,
    # and three of its own recorded facts mean it did NOT finish measuring:
    # the bisect ran out of `PROBE_REQUEST_BUDGET` (16, where a three-bad-
    # column spread needs roughly 40 asks), a union of separately accepted
    # groups was itself refused (acceptance is not per column on that type),
    # or the probe failed for a reason that is not a refusal. In all three
    # the accepted set is "the largest set verified so far", every slice of
    # that type then goes out with it for the whole run, and for a column
    # like `Memo`, `SplitAccount`, `Quantity` or `Class` that is content the
    # run silently never asked for -- on a file we cannot re-read. Raising
    # the budget would not change the claim, because the search is capped
    # either way; what matters is that an unfinished measurement is loud.
    COLUMNS_UNMEASURED_REASON:
        "at least one report type's accepted column set was not measured to "
        "the end (bounded, not independent, the probe failed, it converged "
        "to no column, or a column the completeness proofs read did not map "
        "even with the proof columns alone), so its slices may have asked "
        "for fewer columns than QuickBooks accepts",
    # The probe's own loss coming back through the resume door.
    # `_probe_columns` measures the accepted set on every invocation (only
    # where the root holds no reusable finished set), while a resume skips
    # the slices a previous invocation recorded -- so a kill plus a different
    # probe outcome would leave a manifest whose `accepted_columns` describes
    # only the slices read after the kill: slices stored with a narrow set,
    # a resumed probe accepting the full set, and the manifest ending
    # `columns: 75, columns_bounded: false` with `unverified: []` and exit 0.
    # The per-type `columns_mismatched` count says how many slices to re-ask
    # with `--reports-only`, and that invocation really does: a line carrying
    # another column count than the request it would send is not recorded.
    COLUMNS_CHANGED_REASON:
        "stored report slices carry a different column set than this run's "
        "own probe measured, so the accepted set does not describe every "
        "slice of those types (re-ask them with --reports-only)",
    # The whole-plan sibling of COLUMNS_UNMEASURED_REASON: if every probed
    # type's accepted set comes back empty, every slice of the run carries no
    # `IncludeColumn` child and QuickBooks answers each with its own default
    # layout. Per type that is a legal measured result (`bounded: false`
    # after a finished search), which is why no per-type gate can see it;
    # over the whole plan it says the probe measured nothing. A file on which
    # QuickBooks really accepts no column on any type would fail here too,
    # and that is the right side to be loud on: the alternative is a run that
    # reads thousands of slices with the wrong request shape while the exit
    # code says nothing.
    COLUMNS_ALL_EMPTY_REASON:
        "every probed report type came back with an EMPTY accepted column "
        "set, so every slice would be read with no IncludeColumn child at "
        "all -- that is a broken probe, not a measurement",
    # The per-type child-validity gate. A schema-valid child a report query
    # group declares is not necessarily one QuickBooks accepts for every
    # report TYPE in that group, and the XSD gate is blind to the difference
    # by construction -- the request is a valid instance either way. Learning
    # it at request time costs one refused slice per request. So the measured
    # table and the plan must agree, and a plan that still carries a pair
    # measured as refused is a plan sending a request we already know is
    # invalid. Recomputed from the plan and the table, never trusted as a
    # stored key.
    CHILD_VALIDITY_REASON:
        "the report plan still sends a (report type, child) pair QuickBooks "
        "measured as refused for that type, so those slices will be refused "
        "again (regenerate the table with gen_child_validity.py)",
    # On the Rock Castle sample file every PaycheckRet and every
    # PayrollLiabilityCheckRet comes back EMPTY with status 0. The count
    # reconciliation cannot see it -- the records were counted -- and nothing
    # excuses it: QuickBooks said OK. So it is loud, by type, and the line
    # names where those transactions' content WAS read.
    RECORDS_EMPTY_REASON:
        "at least one record type came back with EMPTY records (status 0, "
        "a Ret with no field at all) and its content is not proven read "
        "elsewhere: a type is excused only when EVERY record is an empty "
        "shell and EVERY one of its TxnIDs is in TransactionQuery's rows "
        "and matched in the Journal (the types, and what was missing, are "
        "on the records-without-content line and in manifest "
        "`records_without_content`)",
    # AuditTrail slices can answer `done` with a TotalRow and no DataRow while
    # the same file's transactions carry TimeModified values in nearly every
    # month, and the run would exit 0. A `done` with zero rows is not
    # agreement.
    REPORT_EMPTY_REASON:
        "at least one report slice answered done with NO data row over a "
        "period in which the extracted records say that report has rows "
        "(AuditTrail: a transaction created or modified in it), so an "
        "empty answer was taken for the content (the types and slice "
        "counts are on the reports-empty line and in manifest "
        "`report_emptiness`; an empty Journal month is guarded by the "
        "posting pass instead, journal_posting_txn_absent)",
    REPORT_FILTER_REASON:
        "at least one event-dated report slice (AuditTrail) came back with a "
        "subtitle naming another entered/last-modified window than the one "
        "the request asked for, so QuickBooks did not honour the filter and "
        "its rows answer another question (the types and slice counts are "
        "on the reports-filter line and in manifest `report_filter`)",
    REPORT_FILTER_UNREADABLE_REASON:
        "at least one event-dated report slice (AuditTrail) came back with "
        "no subtitle, or one that is not an Entered/Last Modified window "
        "this tool can read, so nothing shows the filter was honoured (the "
        "types and slice counts are on the reports-filter line and in "
        "manifest `report_filter`)",
    REPORT_UNCOUNTABLE_REASON:
        "at least one report slice's data rows could not be counted (no "
        "data_rows on its sidecar line and its stored response unreadable) "
        "over a period in which the extracted records say that report has "
        "rows (AuditTrail: a transaction created or modified in it), so "
        "nothing shows it was answered (the types are on the "
        "data-rows-not-countable line and in manifest `report_emptiness`)",
}
# The reasons a run RECORDS and this module cannot recompute from the
# manifest. `unverified_claims()` recomputes its other two from the
# reconciliation and the report entries rather than trusting a stored key,
# which it cannot do for this one: the evidence is a response's own
# subtitle, and no response text may be stored (the no-record-content rule).
# So the stored claim is kept, and the only thing that can write it is the
# verification itself.
STORED_UNVERIFIED_REASONS = frozenset({report_requests.UNVERIFIED_REASON})


def error_type(step):
    """The type name an error step belongs to ("Currency:all" -> "Currency").
    A step that is not a type's ("host", "attachments") answers None."""
    name = str(step or "").split(":", 1)[0]
    return name if name in TARGETS_BY_NAME else None


def error_class(step, status_code):
    """"known_gap" or "unexpected" for one error entry."""
    name = error_type(step)
    # `KNOWN_GAPS.get(name) == status_code` would be wrong: a type that is
    # not in the list at all answers None, and a COM failure (a dead session)
    # has no status code either, so every transport failure would come back a
    # known gap. Both halves have to be present.
    if name in KNOWN_GAPS and status_code is not None:
        return "known_gap" if KNOWN_GAPS[name] == status_code else "unexpected"
    return "unexpected"


def error_entry(step, exc=None, status_code=None, message=None):
    """One manifest error. Messages go through qbxml._message, so a quoted
    name or ID QuickBooks put in its text is redacted.

    The class is decided here, where the type and the status code are both
    known, so every manifest write — including the partial ones during the
    run — already carries it.
    """
    if isinstance(exc, QBStatus):
        status_code = exc.status_code if status_code is None else status_code
    return {
        "step": step,
        "statusCode": status_code,
        "message": _message(message if message is not None else exc),
        "class": error_class(step, status_code),
    }


# ---------------------------------------------------------------------------
# The session, re-openable after a dead one
# ---------------------------------------------------------------------------

class SessionEnded(QBError):
    """The session cannot go on, so the run ends here instead of turning
    every remaining slice into its own error entry. Its two causes are the
    subclasses; every handler that re-raises `CompanyFileChanged` re-raises
    this too, so neither cause is caught per slice as a plain transport
    failure."""


class CompanyFileChanged(SessionEnded):
    """A reopened session reports a different company file than the one the
    guard accepted. Never caught per slice as a plain transport failure: the
    accepted path is what the extract root was checked against."""


class SessionLost(SessionEnded):
    """A dead session that could not be reopened.

    After a QuickBooks crash the program terminates, so the next session has
    to START it. Intuit's unattended mode does exactly that for an
    application the company's admin authorized "Yes, allow access even if
    QuickBooks is not running" (ProGuide pp.36, 51): `SessionHolder.reopen()`
    names the accepted company file in BeginSession and the SDK launches
    QuickBooks in the background on it. When that is not authorized,
    BeginSession fails (p.48) -- and so does a reopen against a QuickBooks
    that is still showing its crash dialog or a modal window. Retrying
    forever would spend the night on it, so the run stops here, loudly, with
    the exact recovery instruction (`SESSION_LOST_MESSAGE`). Terminal for the
    holder, like a changed company file: every later open answers the same.
    """


class InterruptedInFlight(QBError):
    """A planned slice a previous invocation had IN FLIGHT when it ended
    (`IN_FLIGHT_NAME`). It is not sent again as it was: it is the slice whose
    request may have crashed QuickBooks, and a crash only ends a run through
    a kill (the blocked call never returns). `split_reason` ->
    `SPLIT_IN_FLIGHT`."""

    def __init__(self):
        super().__init__("this request was in flight when a previous run "
                         "ended, so it is re-asked in smaller slices, never "
                         "identically")


class ColumnMapBroken(QBError):
    """A report response whose column map does not hold.

    QuickBooks answered with status 0 and described its columns wrongly: a
    declared column set that is not the requested `IncludeColumn` set plus
    `Blank`, cells under a colID no `ColDesc` declares, a `NumColumns` that
    is not the `ColDesc` count, or values whose shape clashes with their
    column's declared `dataType` class (`crosscheck.column_map`). QuickBooks
    does this for large `IncludeColumn` sets. Nothing downstream may read such
    a response as labelled data, so its JSON is never written; its raw page is
    (`raw`), because that page is the evidence.

    It is an ERROR, not a refusal: QuickBooks refused nothing, and a refusal
    is a statement about the request the run can learn from, while this is a
    response nobody can read. A slice that could not be read is treated the
    same way -- an `error` line, one error entry per type (`unexpected`, so
    the run fails) and `report_slices_errored` on every later resume that
    still finds the line -- so the failure reaches the exit code by the path
    that already exists. The error entry's message is the reason key alone, so
    all of a type's broken slices are one entry; each slice's counts are on
    its own sidecar line (`detail`).
    """

    def __init__(self, check, raw=()):
        self.check = check
        self.raw = list(raw)
        self.detail = crosscheck.column_map_summary(check)
        super().__init__(
            "%s: QuickBooks answered with status 0 and a column map that "
            "does not hold, so the response was not stored as labelled data"
            % crosscheck.COLUMN_MAP_BROKEN)


def probe_required_columns(report_type):
    """The columns R5's probe asks first and locks for `report_type`: the
    proof columns for a type a proof reads by column (the Journal, the Cash
    GeneralLedger: `crosscheck.COLUMN_READ_REPORT_TYPES`), nothing for any
    other."""
    return (crosscheck.READ_COLUMNS
            if report_type in crosscheck.COLUMN_READ_REPORT_TYPES else ())


def probe_answer(check):
    """A `report_requests.ProbeAnswer` from one response's column map."""
    structure = crosscheck.column_map_structure_holds(check)
    return report_requests.ProbeAnswer(
        rows=check.data_rows, declared=check.declared, integral=check.ok,
        undeclared=check.undeclared, contradicting=check.contradicting,
        # The only fault is the missing `Blank` column.
        blank_only=(not check.ok and structure and not check.contradicting
                    and tuple(check.missing) == (crosscheck.BLANK_COLUMN,)
                    and not check.unrequested),
        # For the probe trace.
        missing=tuple(check.missing), clashing=tuple(check.clashing))


class SessionDied(QBError):
    """The request in flight died with the session.

    Raised by the report runner AFTER the session was reopened, so the slice
    that was being answered can be asked again ONE RUNG SMALLER
    (`split_reason` -> `SPLIT_SESSION_DIED`) and never identically: a request
    whose response crashed QuickBooks (`Unrecoverable Error 30674 10300`)
    crashes it again when it is sent again. Never raised for a session that was
    already dead before the request went out -- that request never ran, and
    asking it again is safe.
    """

    def __init__(self, cause):
        self.cause = cause
        super().__init__("the session died during this request (%s); it is "
                         "re-asked in smaller slices, never identically"
                         % _message(cause))


class ProbeCrashed(QBError):
    """R5's column probe for one type could not be finished because its
    requests died with the session (or a previous invocation had one in
    flight at a crash) over every probe period. The type then goes out in
    QuickBooks' DEFAULT layout and is `failed`
    (unmeasured, loud) -- never with the full candidate set."""

    def __init__(self, cause):
        self.cause = cause
        super().__init__("the column probe's request died with the session "
                         "over every probe period (%s); the type is sent in "
                         "QuickBooks' default layout" % _message(cause))


# A reopen gets this many tries, this far apart, before the run stops
# (`SessionLost`). After a crash QuickBooks takes a while to terminate, and a
# BeginSession that lands while the old process is still exiting fails for
# that reason alone (0x80040408, "could not start QuickBooks", is what a
# second instance reports). A minute in all; a reopen that cannot succeed in
# a minute will not succeed by morning either, and the stop is the loud one.
REOPEN_ATTEMPTS = 3
REOPEN_WAIT_SECONDS = 20.0
# The authorization a reopen needs to restart QuickBooks by itself. Intuit's
# own words and menu path (ProGuide p.36 for the choice, p.51 and p.52 for
# where an admin sets it on an application already authorized), so the
# instruction quotes the dialog instead of paraphrasing it.
UNATTENDED_SETUP = (
    "as the QuickBooks admin: Edit > Preferences > Integrated Applications > "
    "Company Preferences, select this application, Properties, and on Access "
    "Rights allow it to log in automatically -- the authorization dialog's "
    "choice Yes, allow access even if QuickBooks is not running "
    "(docs/troubleshooting.md: QuickBooks cannot open the company file)")
# What the exception and its error entry carry: short, because a stored
# message is cut at `qbxml.MAX_MESSAGE_LEN` (300), and free of quotes,
# because `_message` redacts a quoted span. The full instruction is the
# `!! SESSION LOST` line (`Printer.session_lost`), printed once with the root.
SESSION_LOST_MESSAGE = (
    "QuickBooks could not be reopened on the company file this run started "
    "on (%s), so the run stopped; the SESSION LOST line and "
    "docs/troubleshooting.md say how to continue with --resume")
# Appended when QBCFMonitorService is found stopped at that moment.
SERVICE_STOPPED_SUFFIX = (
    ". QBCFMonitorService is stopped: start it as an administrator first")
# Appended when it is still pending (starting, stopping, ...) after the wait,
# named by its state, never called stopped.
SERVICE_PENDING_SUFFIX = (
    ". QBCFMonitorService is not running (state: %s): wait a minute and run "
    "this again")


class SessionHolder:
    """One open QuickBooks session that can be replaced. A dead session is
    not recoverable, so the slice that hit it is restarted on a new one.

    `company_file` only ever holds a path the caller accepted. `main` runs
    refuse_root(check_company=True) on the first open and then calls
    `accept_company_file()`; from that moment a reopen that reports a
    different file raises CompanyFileChanged instead of replacing the value.
    Without the pin, a dead session -- the documented failure of a long
    unattended run -- re-read GetCurrentCompanyFileName and overwrote
    `company_file` with a path no guard had seen, and `run_attachments` reads
    exactly that attribute, so with the default `--attachments copy` the run
    would have indexed and copied files from next to whichever company file was
    open by then, including one inside this repository.
    """

    def __init__(self, qbxml, processor=None, sleep=None,
                 attempts=None, wait=None, service=None):
        self._qbxml = qbxml
        # The reader of QBCFMonitorService's state (`qbxml.service_state`
        # takes it), read once when a reopen gives up, to name the cause.
        self._service = service
        self.service_stopped = False
        # The pending word (`starting`, `stopping`, ...) when the service was
        # still changing state at that moment, else None.
        self.service_pending = None
        self._processor = processor
        self._stack = None
        self._session = None
        self._accepted = None
        # The accepted path itself, as QuickBooks reported it, for
        # `reopen()`. `_accepted` is its comparable form and cannot be handed
        # back to BeginSession (it is lower-cased).
        self._accepted_path = None
        self._refused = None
        self._lost = None
        # A test seam, like `processor`: a reopen waits between tries, and a
        # suite that slept for real would not be run.
        self._sleep = sleep or time.sleep
        # Read at construction rather than bound as defaults, so a suite can
        # narrow the module's two figures for one test.
        self._attempts = max(int(REOPEN_ATTEMPTS if attempts is None
                                 else attempts), 1)
        self._wait = float(REOPEN_WAIT_SECONDS if wait is None else wait)
        self.company_file = None
        self.opens = 0
        # Sessions reopened after a dead one (manifest: `sessions_reopened`).
        self.reopens = 0

    def open(self, company_file=""):
        # Terminal once refused: the answer cannot un-change, and every
        # remaining slice would otherwise open a COM session to be told the
        # same thing. The run fails loudly either way (exit 1).
        if self._refused is not None:
            raise CompanyFileChanged(self._refused)
        if self._lost is not None:
            raise SessionLost(self._lost)
        self.close()
        stack = contextlib.ExitStack()
        session, company_file = stack.enter_context(
            open_session(self._qbxml, self._processor, company_file))
        # Counted before the check: the COM session really was opened, and
        # `sessions_opened` in the manifest says how many were.
        self.opens += 1
        if (self._accepted is not None
                and company_file_key(company_file) != self._accepted):
            # The path itself is company data and stays out of the message.
            with contextlib.suppress(Exception):
                stack.close()
            self._refused = (
                "QuickBooks now has a different company file open than the "
                "one this run was checked against. Open the company file "
                "this run started on and run it again with --resume.")
            raise CompanyFileChanged(self._refused)
        self._stack = stack
        self._session = session
        self.company_file = company_file
        return session

    @property
    def accepted_path(self):
        """The accepted company file as QuickBooks reported it, or None.
        `manifest.json -> arguments.company_file_path` records it, so a
        `--resume` or `--reports-only` can start QuickBooks on it."""
        return self._accepted_path

    def accept_company_file(self):
        """Pin the company file the caller's guard has just accepted."""
        self._accepted = company_file_key(self.company_file)
        self._accepted_path = self.company_file or None
        return self._accepted

    def reopen(self):
        """A new session after a dead one, ON THE ACCEPTED COMPANY FILE.

        The path goes to BeginSession (`qbxml.open_session`), which is what
        lets an authorized application restart a QuickBooks that crashed:
        with `localQBD` and QuickBooks not running, the SDK launches it in
        unattended mode on the named file (ProGuide p.51). With QuickBooks
        still running on that file the path changes nothing. Nothing here
        clicks, dismisses or answers any QuickBooks window, and no
        preference or authorization is touched.

        The pin still holds: whatever QuickBooks opens, `open()` compares it
        with the accepted file and raises `CompanyFileChanged` on a
        difference -- the path asks for a file, it does not prove one.

        `REOPEN_ATTEMPTS` tries, `REOPEN_WAIT_SECONDS` apart; then
        `SessionLost`, terminal and loud. Before a file was accepted (the
        first open is `main()`'s own) there is no path to name and "" is
        used.
        """
        if self._refused is not None:
            raise CompanyFileChanged(self._refused)
        if self._lost is not None:
            raise SessionLost(self._lost)
        # The accepted path first -- the one spelling that lets the SDK
        # START QuickBooks on that file -- then "", the file QuickBooks has
        # open. The second is kept because BeginSession with an explicit path
        # against a QuickBooks that is still running on that file may behave
        # differently, and losing a reopen that works would turn a
        # recoverable dead session into a stopped run. The pin judges both.
        paths = [self._accepted_path] if self._accepted_path else []
        paths.append("")
        last = None
        for attempt in range(self._attempts):
            if attempt:
                self._sleep(self._wait)
            for path in paths:
                try:
                    session = self.open(path)
                except CompanyFileChanged:
                    raise
                except QBError as exc:
                    last = exc
                    continue
                self.reopens += 1
                return session
        code = getattr(last, "hresult", None)
        cause = ("last error 0x%08X" % (code & 0xFFFFFFFF)
                 if isinstance(code, int) else "no session")
        self._lost = SESSION_LOST_MESSAGE % cause
        # The run is already over; re-reading the service names the cause of
        # a QuickBooks that will not come back, when it is the one.
        # Read-only, and the message stays short and quote-free.
        state, word = qbxml.service_reading(self._service)
        if state == qbxml.SERVICE_STOPPED:
            self.service_stopped = True
            self._lost += SERVICE_STOPPED_SUFFIX
        elif state == qbxml.SERVICE_PENDING:
            self.service_pending = word
            self._lost += SERVICE_PENDING_SUFFIX % word
        raise SessionLost(self._lost)

    def ended(self):
        """The message of a terminal stop (`CompanyFileChanged` or
        `SessionLost`) once one happened, else None."""
        return self._refused or self._lost

    def session(self):
        if self._session is not None:
            return self._session
        # A session that is gone AFTER a file was accepted is a reopen, so
        # it names that file and obeys the same terminal stop.
        if self._accepted is not None:
            return self.reopen()
        return self.open()

    def close(self):
        stack, self._stack, self._session = self._stack, None, None
        if stack is not None:
            with contextlib.suppress(Exception):
                stack.close()


# ---------------------------------------------------------------------------
# Slices
# ---------------------------------------------------------------------------

def newest_spike_result(directory=None):
    pattern = os.path.join(directory or paths.baselines_dir(),
                           "spike-*.json")
    found = sorted(glob.glob(pattern))
    return found[-1] if found else None


def _read_spike_result(path):
    """A spike result file as a dict, or None when it cannot be read."""
    try:
        with open(path, encoding="utf-8") as handle:
            loaded = json.load(handle)
    except (OSError, ValueError):
        return None
    return loaded if isinstance(loaded, dict) else None


def baseline_company(result):
    """The company file a spike result was counted on, as the comparable
    file name it records (`company_file.path`, a base name), or ""."""
    company = result.get("company_file") if isinstance(result, dict) else None
    name = company.get("path") if isinstance(company, dict) else None
    return os.path.normcase(spike._file_name(str(name or "")).strip())


def baseline_matches(result, company_file):
    """True when `result` was counted on the company file `company_file`.

    A spike result records the file's base name only (no folder, so no
    folder path is stored), so two files of one name in two folders match;
    the year span and counts of another company's file never do, because a
    different name never matches."""
    name = os.path.normcase(spike._file_name(str(company_file or "")).strip())
    return bool(name) and baseline_company(result) == name


def baseline_current(result):
    """True when `result` was counted by this version of the code."""
    return isinstance(result, dict) and \
        result.get("tool_version") == spike.TOOL_VERSION


def find_baseline(company_file, directory=None):
    """(path, result) of the newest readable baseline in the baselines
    folder that was counted on `company_file`, preferring one counted by
    this version; (None, None) when there is none. Another company file's
    baseline is never returned, however new."""
    pattern = os.path.join(directory or paths.baselines_dir(),
                           "spike-*.json")
    stale = (None, None)
    for path in sorted(glob.glob(pattern), reverse=True):
        result = _read_spike_result(path)
        if result is None or not baseline_matches(result, company_file):
            continue
        if baseline_current(result):
            return path, result
        if stale[0] is None:
            stale = (path, result)
    return stale


def auto_baseline_wanted(args):
    """Whether this run counts the company file itself at its start: every
    full (unrestricted) run without `--spike` does, `--resume` and
    `--reports-only` included, so the counts it is judged against describe
    the file as it is now. Saved baselines are only read by narrowed runs
    and by the dry run's planning."""
    return (not getattr(args, "spike", None)
            and not invocation_restrictions(args))


class CountIncomplete(QBError):
    """The in-run count could not count every type: a request failed in
    transport (no status code from QuickBooks) and failed again when asked
    once more. Such a count is not a baseline and is never saved."""


def count_transport_failed(entry):
    """True for a spike `counts` entry whose count failed in TRANSPORT: the
    request raised (a COM error, a dead session) instead of QuickBooks
    answering a status code. A refusal (3250 and the like) carries its
    status code and is the file's own answer, not a failure of the count."""
    return (isinstance(entry, dict) and entry.get("method") == "error"
            and entry.get("statusCode") is None
            and str(entry.get("hresult") or "").upper()
            != "0X%08X" % PARSE_ERROR_HRESULT)


_COUNT_REQUEST_RE = re.compile(r"<([A-Za-z0-9]{1,60}?)Rq[\s>/]")


class CountSession:
    """The run's own session as `spike.run` sees it, for the in-run count.

    Every request goes out under the run's `StallWatch` (named
    `count_<Request>`, so a hang is reported while it is still blocked and
    QuickBooks' crash dialog is recovered exactly as in the record and
    report phases), through `holder.session()`. After a request failed in
    transport the next one first reopens the session on the accepted company
    file (`StallWatch.reopening`), the record path's own rule. `qbxml` is
    this object's: `spike.run` sets the negotiated version on it and builds
    its envelopes from it."""

    def __init__(self, holder, watch, qbxml_version):
        self._holder = holder
        self._watch = watch
        self._dead = False
        self.qbxml = qbxml_version

    def send(self, xml):
        names = [name for name in _COUNT_REQUEST_RE.findall(xml)
                 if name not in ("QBXMLMsgs", "QBXMLSubscriptionMsgs")]
        key = "count_" + (names[0] if names else "request")
        with self._watch.request(key):
            if self._dead:
                with self._watch.reopening():
                    self._holder.reopen()
                self._dead = False
            try:
                return self._holder.session().send(xml)
            except SessionEnded:
                raise
            except QBError as exc:
                if is_parse_error(exc):
                    # QuickBooks answered: it could not parse the request
                    # at this version. The session is alive (`call` asks
                    # again at FALLBACK_QBXML, as the extractor does).
                    raise
                # Whatever the watch saw belongs to this failure.
                self._watch.take_crash()
                self._dead = True
                raise

    def stop_iterator(self, name, iterator_id):
        if not iterator_id:
            return
        with contextlib.suppress(QBError):
            self.send(qbxml.envelope(self.qbxml, qbxml.query_body(
                name, iterator="Stop", iterator_id=iterator_id)))

    def call(self, body, rs_tag):
        """One request; a parse error at a version above FALLBACK_QBXML is
        asked once more at FALLBACK_QBXML, the extractor's own fallback, so
        a host that cannot parse the newer version still gets counted."""
        try:
            text = self.send(qbxml.envelope(self.qbxml, body))
        except QBError as exc:
            if not is_parse_error(exc) or self.qbxml == FALLBACK_QBXML:
                raise
            text = self.send(qbxml.envelope(FALLBACK_QBXML, body))
        return qbxml.parse_response(text, rs_tag)


def _recount_failures(session, result, say=spike.say_line):
    """Ask every count that failed in transport once more, in the same
    session, and the transaction tally when it failed; returns the names
    that still failed (empty: the count is complete). `result` is updated
    in place: its counts, tally and error entries are the second answer's."""
    counts = result["counts"]
    failed = [target for target in spike.COUNT_TARGETS
              if count_transport_failed(counts.get(target.name))]
    tally_failed = any(error.get("step") == "transactions"
                       for error in result["errors"])
    if not failed and not tally_failed:
        return []
    say("baseline: %d count(s) failed in transport; asked again once"
        % (len(failed) + (1 if tally_failed else 0)))
    retried = {"count:" + target.name for target in failed}
    errors = [error for error in result["errors"]
              if error.get("step") not in retried
              and not (tally_failed and error.get("step") == "transactions")]
    still = []
    for target in failed:
        entry = spike.count_target(session, target)
        counts[target.name] = entry
        if entry["method"] == "error":
            errors.append(spike._error(
                "count:" + target.name,
                message="status %s: %s" % (entry["statusCode"],
                                           entry["statusMessage"])))
            if count_transport_failed(entry):
                still.append(target.name)
    if tally_failed:
        last_year = datetime.date.today().year
        agg, total, tally_errors = spike.step_transactions(session, last_year,
                                                           say)
        if tally_errors:
            errors += tally_errors
            still.append("transactions")
        else:
            result["transactions"] = {key: agg[key] for key in sorted(agg)}
            result["transactions_total"] = total
    if "transactions" not in still:
        steps = {error.get("step") for error in errors}
        errors += [error for error in spike.payroll_count_errors(
            counts, result["transactions"]) if error["step"] not in steps]
    result["errors"] = errors
    return still


def count_baseline(holder, printer, args, public_root=None, clock=None,
                   desktop=None, directory=None, say=spike.say_line,
                   root=RUN_AGAIN):
    """The in-run count: `spike.run` (what `ledgerferry count` runs) in this
    run's session, under the run's stall watch and crash recovery, with
    every transport failure asked once more (`_recount_failures`).

    Returns (path, result) and saves the result into the baselines folder
    (path None when it could not be written: the run goes on with it).
    Raises `CountIncomplete` when a type still could not be counted -- such
    a count is never saved and never used -- and lets `SessionEnded` through.
    """
    # `root` is what the recovery lines name: the existing root of a
    # --resume / --reports-only run, else RUN_AGAIN (no root exists yet).
    watch = StallWatch(
        printer, getattr(args, "stall_seconds", DEFAULT_STALL_SECONDS),
        root=root, clock=clock,
        auto_recover=getattr(args, "auto_recover", True), desktop=desktop)
    session = CountSession(holder, watch, args.qbxml or DEFAULT_QBXML)
    watch.begin()
    try:
        result = spike.run(session, holder.company_file, args.qbxml,
                           public_root=public_root, say=say)
        still = _recount_failures(session, result, say)
    finally:
        watch.stop()
    ended = holder.ended()
    if ended:
        # A refused reopen (another company file is open) is its own cause,
        # not a lost session: raise it as such so the caller says so.
        refused = getattr(holder, "_refused", None)
        if refused:
            raise CompanyFileChanged(refused)
        raise SessionLost(ended)
    if still:
        raise CountIncomplete(
            "count incomplete -- %d type(s) could not be counted (%s) after "
            "a second try; nothing was saved and no record was read. Run "
            "again." % (len(still), ", ".join(still[:6])))
    say("baseline: counted %d types in %.1f s"
        % (len(result["counts"]), float(result.get("seconds_total") or 0)))
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    path = os.path.join(directory or paths.baselines_dir(),
                        "spike-%s.json" % stamp)
    try:
        spike.write_result(result, path)
    except (OSError, spike.SchemaError) as exc:
        say("warning: the baseline could not be saved (%s); this run uses "
            "it without saving it" % type(exc).__name__)
        return None, result
    return path, result


def baseline_used_line(path, result):
    """`baseline: using <file> (counted <started_at>)` for a saved or named
    baseline, or None when there is none to name."""
    if not isinstance(result, dict):
        return None
    started = result.get("started_at")
    return "baseline: using %s (counted %s)" % (
        spike._file_name(path) if path else "-",
        started if isinstance(started, str) and started else "at an unknown "
        "time")


def load_spike_dates(path):
    """{type: (min year, max year)} from a spike result file, dates only."""
    try:
        with open(path, encoding="utf-8") as handle:
            loaded = json.load(handle)
    except (OSError, ValueError):
        return None
    return spike_dates(loaded)


def spike_dates(loaded):
    """{type: (min year, max year)} from a loaded spike result."""
    transactions = loaded.get("transactions") if isinstance(loaded, dict) else None
    if not isinstance(transactions, dict):
        return None
    dates = {}
    # The tally is keyed by TxnType, which spells two payroll queries
    # differently; read by query name like spike_baseline.
    for name, entry in spike.tally_by_query(transactions).items():
        if name not in TARGETS_BY_NAME or not isinstance(entry, dict):
            continue
        years = [int(entry[key][:4]) for key in ("min_date", "max_date")
                 if isinstance(entry.get(key), str) and _DATE_RE.match(entry[key])]
        if years:
            dates[name] = (min(years), max(years))
    return dates


def overall_years(dates):
    """(first, last) over every type's spike dates, or None when there are
    none.

    The run's own year span: the union of what the spike saw, which is what a
    sliced type with no date of its own is read at (Extractor.plan) and what
    a year window is judged against (restrictions_of). Both use this one
    derivation, so a type with no date of its own is never read as one
    unbounded request.
    """
    years = [year for pair in (dates or {}).values() for year in pair
             if isinstance(year, int) and not isinstance(year, bool)]
    return (min(years), max(years)) if years else None


def year_slices(first_year, last_year):
    """[(label, filter XML)] for a closed year range."""
    return [(str(year), txn_date_range("%04d-01-01" % year,
                                       "%04d-12-31" % year))
            for year in range(first_year, last_year + 1)]


def _transaction_range(from_date=None, to_date=None):
    """<TransactionDateRangeFilter> with one or both ends. Group TxnDateRange
    makes both FromTxnDate and ToTxnDate optional, which is what lets the
    two open-ended slices exist at all."""
    children = []
    for tag, value in (("FromTxnDate", from_date), ("ToTxnDate", to_date)):
        if value is None:
            continue
        if not _DATE_RE.match(str(value)):
            raise ValueError("date must be YYYY-MM-DD")
        children.append(filter_element(tag, value))
    if not children:
        raise ValueError("a date range needs at least one end")
    return filter_element("TransactionDateRangeFilter", children=children)


def transaction_slices(first_year, last_year, open_ends=True, base=""):
    """[(label, filter XML)] for the cross-type TransactionQuery.

    One slice per year, and -- unless the operator narrowed the years on
    purpose -- `before` (everything up to the last day before the first
    year) and `after` (everything from the first day after the last year).
    Together they PARTITION the date axis: no date falls in two slices and
    none falls in no slice, so a span borrowed from the spike can be too
    narrow and still lose nothing. `base` is the request's own filter
    (TransactionDetailLevelFilter), which follows the date filter in group
    TransactionFilter.
    """
    out = []
    if open_ends:
        out.append(("before", _transaction_range(
            to_date="%04d-12-31" % (first_year - 1)) + base))
    for year in range(first_year, last_year + 1):
        out.append((str(year), _transaction_range(
            "%04d-01-01" % year, "%04d-12-31" % year) + base))
    if open_ends:
        out.append(("after", _transaction_range(
            from_date="%04d-01-01" % (last_year + 1)) + base))
    return out


# ---------------------------------------------------------------------------
# Requests whose required references come from extracted records
# ---------------------------------------------------------------------------
#
# A reference is a ListID QuickBooks itself returned in a record this run
# extracted, and it goes into ONE place: the request. It is never printed,
# never written to the manifest, the sidecar or a slice label (a slice is
# labelled by its ordinal, `r00001`, in ListID order), and a value that is
# not shaped like a ListID is counted and dropped rather than sent or shown.
# IDTYPE is a string of at most 36 characters (qbxmltypes180.xsd); QuickBooks
# writes them as hex-like groups joined by `-`, so letters, digits and `-`
# are the whole alphabet, and nothing in it is markup.
_LIST_ID_RE = re.compile(r"\A[A-Za-z0-9][A-Za-z0-9-]{0,35}\Z")
# What the dry run puts where a record's ListID goes: the request's SHAPE is
# the contract the XSD gate checks, and a placeholder is not a record.
PLACEHOLDER_LIST_ID = "LISTID-FROM-A-RECORD"
# A GUID-shaped owner for the dry run's "every owner" request, so the XSD gate
# validates a multi-owner OwnerID list and not only `0`.
PLACEHOLDER_OWNER = "{00000000-0000-0000-0000-000000000000}"
_PARAMETER_LABEL = "r%05d"


class ParameterSourceMissing(QBError):
    """The records a parameterised request reads its references from are not
    in this root (the type was never read here). Recorded as an error entry
    for the parameterised type, never silently planned as empty."""


def _record_data(records):
    for record in records:
        data = record.get("data") if isinstance(record, dict) else None
        if isinstance(data, dict):
            yield data


def _ref_list_id(value):
    """The ListID of a `*Ref` element as to_json stored it, or None."""
    if isinstance(value, dict):
        value = value.get("ListID")
    return value if isinstance(value, str) else None


def _is_true(value):
    return isinstance(value, str) and value.strip().lower() == "true"


def parameter_values(name, records):
    """(sorted distinct ListIDs, how many candidates were not a ListID).

    `records` is {source type: iterable of stored records} for the types
    PARAMETER_SOURCES names for `name`. The rules, one per request:

      BillToPay               every Vendor's own ListID;
      ItemAssembliesCanBuild  every ItemInventoryAssembly's own ListID;
      SalesTaxReturnLine      every distinct ItemSalesTax.TaxVendorRef, and
                              every Vendor flagged IsSalesTaxAgency or
                              IsTaxAgency -- both are what a
                              TaxAgencyVendorRef names.
    """
    candidates = []
    if name == "BillToPay":
        candidates = [data.get("ListID")
                      for data in _record_data(records.get("Vendor", ()))]
    elif name == "ItemAssembliesCanBuild":
        candidates = [data.get("ListID") for data in _record_data(
            records.get("ItemInventoryAssembly", ()))]
    elif name == "SalesTaxReturnLine":
        candidates = [_ref_list_id(data.get("TaxVendorRef"))
                      for data in _record_data(records.get("ItemSalesTax", ()))
                      if data.get("TaxVendorRef") is not None]
        candidates += [
            data.get("ListID")
            for data in _record_data(records.get("Vendor", ()))
            if _is_true(data.get("IsSalesTaxAgency"))
            or _is_true(data.get("IsTaxAgency"))]
    else:
        raise ValueError("no parameter rule for " + str(name)[:40])
    values, rejected = set(), 0
    for value in candidates:
        if isinstance(value, str) and _LIST_ID_RE.match(value):
            values.add(value)
        else:
            rejected += 1
    return sorted(values), rejected


def _list_ref(tag, list_id):
    if not _LIST_ID_RE.match(str(list_id)):
        raise ValueError("not a ListID")
    return filter_element(tag, children=(filter_element("ListID", list_id),))


def parameter_slices(name, values, as_of=None):
    """[(label, filter XML)]: one slice per reference, labelled by ordinal.

    `as_of` is ItemAssembliesCanBuild's required TxnDate
    (`assembly_build_date`); the other two take none.
    """
    out = []
    for index, value in enumerate(values, 1):
        if name == "BillToPay":
            filters = _list_ref("PayeeEntityRef", value)
        elif name == "ItemAssembliesCanBuild":
            if not _DATE_RE.match(str(as_of or "")):
                raise ValueError("ItemAssembliesCanBuild needs a TxnDate")
            filters = (_list_ref("ItemInventoryAssemblyRef", value)
                       + filter_element("TxnDate", as_of))
        elif name == "SalesTaxReturnLine":
            filters = _list_ref("TaxAgencyVendorRef", value)
        else:
            raise ValueError("no parameter rule for " + str(name)[:40])
        out.append((_PARAMETER_LABEL % index, filters))
    return out


def assembly_build_date(types, spike_result=None, today=None):
    """The TxnDate ItemAssembliesCanBuild is asked as of: the LAST day of the
    period this extraction covered (`report_period`), and today when no
    period can be derived.

    Why that date. The answer is "how many could be built with the
    inventory on hand as of TxnDate", so a date before a recorded
    transaction would leave that transaction out of the computation. The
    period's last day is the end of the latest year any record was sliced
    on, widened by SLICE_WIDEN_YEARS, so it is on or after EVERY transaction
    the extraction read -- future-dated ones included (a file can hold
    BillPaymentChecks dated years ahead) -- and the figure is the one the
    migration needs: the build capacity the extracted inventory implies. It is
    also reproducible: it is derived from the run's own slice plan, so a resume
    asks for the same date, where `today` would drift between invocations.
    """
    end = report_period({"types": types}, spike_result)[1]
    if isinstance(end, str) and _DATE_RE.match(end):
        return end
    return (today or datetime.date.today()).isoformat()


def dataext_owner_ids(records):
    """`0` and then every other distinct OwnerID the DataExtDef records name,
    sorted. A value that is not a GUIDTYPE is dropped (and never shown)."""
    owners = set()
    for data in _record_data(records):
        owner = data.get("OwnerID")
        if isinstance(owner, str) and qbxml.GUID_RE.match(owner) \
                and owner != "0":
            owners.add(owner)
    return PUBLIC_OWNERS + tuple(sorted(owners))


# ---------------------------------------------------------------------------
# Attachments
# ---------------------------------------------------------------------------

_TXN_FOLDER_RE = re.compile(r"^8(0*)([0-9A-Za-z]{1,40}(?:-[0-9A-Za-z]{1,40})?)\Z")
ATTACHMENT_SUBFOLDERS = frozenset({"txn", "inbox"})


def decode_txn_folder(name):
    """QuickBooks names a transaction's attachment folder with a leading 8,
    zero padding and the TxnID. Returns the TxnID, or None when the name does
    not decode."""
    match = _TXN_FOLDER_RE.match(str(name or ""))
    return match.group(2) if match else None


def attachment_roots(company_file, public_root=None):
    """The absolute attachment/document folders, found exactly the way
    spike.probe_attachments finds them (its helpers are reused).

    `company_file` is the path the guard accepted, and nothing else. What
    that rests on, exactly:
      * the only caller passes `holder.company_file`;
      * the extraction starts only after refuse_root(check_company=True)
        accepted that value, which it does only for an absolute path (see
        company_folder), and `main` then pins it with
        `accept_company_file()`;
      * a session reopened after a dead one raises CompanyFileChanged rather
        than replacing the attribute, so the pinned path is the only one
        this function can ever see.
    The third point is the narrow one: without the pin, a reopen would
    re-read GetCurrentCompanyFileName and overwrite the attribute, so this
    docstring's invariant would be false on that path and `--attachments
    copy` could walk a folder no guard saw.
    """
    names = spike._folder_names(company_file)
    roots = []
    if company_file:
        parent = os.path.dirname(company_file)
        for name in spike._listdir(parent):
            full = os.path.join(parent, name)
            if spike._is_real_dir(full) and name.lower() in names:
                roots.append(full)
    public = public_root or spike.default_public_root()
    roots += spike._find_under(
        os.path.join(public, "Documents", "Intuit", "QuickBooks"), 5, names)
    seen, out = set(), []
    for full in roots:
        key = os.path.normcase(os.path.realpath(full))
        if key not in seen:
            seen.add(key)
            out.append(full)
    return out


def copy_and_hash(source, destination):
    """Copy one file, returning (bytes, sha256 of what was read)."""
    os.makedirs(os.path.dirname(destination), exist_ok=True)
    digest = hashlib.sha256()
    size = 0
    with open(source, "rb") as src, open(destination, "wb") as dst:
        for chunk in iter(lambda: src.read(COPY_CHUNK), b""):
            digest.update(chunk)
            size += len(chunk)
            dst.write(chunk)
        dst.flush()
        os.fsync(dst.fileno())
    return size, digest.hexdigest()


# ---------------------------------------------------------------------------
# The run
# ---------------------------------------------------------------------------

def _now():
    return datetime.datetime.now().astimezone().isoformat(timespec="seconds")


class Extractor:
    """Reads every selected target into the store. Nothing here is fatal per
    target: a failure is an error entry and the run goes on."""

    def __init__(self, store, holder, printer, args, spike_dates=None,
                 public_root=None, spike_result=None, spike_file=None,
                 clock=None, desktop=None):
        self.store = store
        self.holder = holder
        self.printer = printer
        self.args = args
        # Liveness. `clock` is a test seam (like `processor` and `probe` in
        # main()): the watch is the one thing in this module whose behaviour
        # IS the passage of time, and a suite that proved it by sleeping for
        # 900 s would not be run. Its thread is started by `run()` /
        # `run_reports_only()` and stopped by `finish()`.
        self.stall = StallWatch(
            printer, getattr(args, "stall_seconds", DEFAULT_STALL_SECONDS),
            root=store.root, clock=clock, crash_record=self._record_crash,
            # The crash dialog is dismissed (Don't Send) and a stuck
            # QuickBooks ended unless --no-auto-recover. `desktop` is main()'s
            # test seam; None is the real one, resolved when it is needed.
            auto_recover=getattr(args, "auto_recover", True),
            desktop=desktop)
        # The planned report slice whose request is out right now, for
        # `_record_crash`; None between requests.
        self._sending = None
        self.spike_dates = spike_dates or {}
        self.public_root = public_root
        self.spike_result = spike_result
        self.spike_file = spike_file
        # {type: count or None} for every type the spike result mentions. A
        # type that is absent from it, or present with a null count, has no
        # NUMBER to check an extraction against, and plan() reads exactly
        # that fact.
        self.baseline_counts = {
            name: count
            for name, (count, _source) in spike_baseline(spike_result).items()}
        self.version = args.qbxml or DEFAULT_QBXML
        self.checkpoint = store.load_checkpoint() if args.resume else {}
        # On a resume the slices read by the earlier run keep their manifest
        # entry (page files and their sha256s), so the proof of what was read
        # survives the restart. The error list is this run's own.
        previous = store.load_manifest() if args.resume else {}
        self.previous_types = previous.get("types") or {}
        # The report phase as the root's LAST invocation left it, read
        # before this one rewrites the manifest. A root written before
        # `PROBE_RECORD_NAME` existed keeps its probe results only here
        # (`_manifest_probes`).
        prior = (previous if args.resume else
                 store.load_manifest() if getattr(args, "reports_only", None)
                 else {})
        self._prior_report_types = prior.get("report_types") or {}
        self._prior_probe = ((prior.get("report_plan") or {}).get("probe")
                             or {})
        self._prior_company_path = ((prior.get("arguments") or {})
                                    .get("company_file_path"))
        self.started_at = _now()
        self.started = time.monotonic()
        self.errors = []
        self.types = {}
        self.reports = {}
        # The report phase: one aggregate per report type, the phase's own
        # bookkeeping, and the reasons it recorded that nothing else can
        # recompute (the fiscal-year verification's verdict).
        self.report_types = {}
        self.report_run = {}
        self.unverified = []
        self._report_errors = set()
        self.host = {}
        # The report types a lesson was learned for and not yet re-planned,
        # and the plan the runner is walking (`_learnable` reads it for the
        # contradiction check).
        self._pending_lessons = set()
        self._plan_items = ()
        # The report types R5's probe measured as
        # answering every request WITHOUT the `Blank` column
        # (`report_requests.NO_BLANK`); their slices are checked without it.
        # Rebuilt by every invocation's probe.
        self._no_blank_types = set()
        # The OwnerID set every owner-carrying request asks for (read
        # back from the DataExtDef records, `dataext_owners`), and per
        # parameterised type the plan built from extracted records and its
        # counts (never a value).
        self.owner_ids = PUBLIC_OWNERS
        self._parameter_plans = {}
        self.parameter_info = {}

    def _record_crash(self, key):
        """The watch thread saw QuickBooks' crash dialog while `key` was in
        flight: keep that slice in `IN_FLIGHT_NAME`, so that if this process
        is killed on the blocked call -- the recovery that works -- the resume
        asks it smaller instead of sending the request that crashed
        QuickBooks again. A plain kill writes nothing, so a resume after it
        reproduces the uninterrupted run's slice set.
        Only the report request the main thread named (`_sending`) is kept:
        a planned slice, R5's probe request or a fiscal-year verification
        candidate,
        never a record slice."""
        sending = self._sending
        if sending is None or sending.get("key") != key:
            return
        entries = self.store.load_in_flight()
        if sending not in entries:
            self.store.write_in_flight(entries + [dict(sending)])

    def _reopen(self):
        """`holder.reopen()` under `StallWatch.reopening()`: after any crash
        recovery in progress, and with the stall clock held, because an
        unattended BeginSession can spend minutes starting QuickBooks."""
        with self.stall.reopening():
            return self.holder.reopen()

    # -- small helpers --------------------------------------------------
    def record_error(self, step, exc=None, status_code=None, message=None):
        self.errors.append(error_entry(step, exc, status_code, message))

    def targets(self):
        if not self.args.only:
            return list(TARGETS)
        wanted = set(self.args.only)
        return [t for t in TARGETS if t.name in wanted]

    def _done(self, target):
        return self.checkpoint.setdefault(
            target.name, {"done_slices": [], "records": 0})

    def gap_variants(self, target):
        """[(label, filters)] of the extra shapes --gap-variants adds.

        Empty unless the flag is set and the type has an entry in
        GAP_VARIANTS (today: Lead only). The flag is a restriction, so a run
        that uses it is never reconciled -- reading one type several times
        over duplicates its records on purpose.
        """
        if not getattr(self.args, "gap_variants", False):
            return []
        return [(label, filters)
                for label, filters, _overrides in GAP_VARIANTS.get(
                    target.name, ())]

    def slice_target(self, target, label):
        """The target one slice is read with.

        Identical to `target` for every ordinary slice. A gap variant may
        override Target fields -- Lead's `plain` variant turns the iterator
        off, which is the one legal shape a real run can never send, because
        LeadQueryRq declares the iterator and request_body always pages it.
        The override map is a table lookup on (type, label), never a guess
        from the label's spelling.
        """
        for name, filters, overrides in (GAP_VARIANTS.get(target.name, ())
                                         + SLICE_VARIANTS.get(target.name,
                                                              ())):
            if name == label and overrides:
                return target._replace(**overrides)
        return target

    # -- parameters from extracted records -------------------------
    def _source_records(self, name):
        """Every stored record of one source type, read back from this root.

        A type this invocation read with 0 records has nothing to read back
        and answers []; a type that was never read here at all raises
        ParameterSourceMissing, because planning its dependants as empty
        would be a silent absence."""
        entry = self.types.get(name) or self.previous_types.get(name)
        try:
            return list(self.store.ndjson_records(name))
        except (OSError, ValueError):
            records = entry.get("records") if isinstance(entry, dict) else None
            if records == 0:
                return []
            raise ParameterSourceMissing(
                "no readable %s records in this root to take the required "
                "references from" % name) from None

    def parameter_plan(self, target):
        """[(label, filter XML)] for a parameterised target, built once per
        invocation from the records its PARAMETER_SOURCES names. A resume
        builds the identical plan, because the source types are on disk
        before this target runs and stay unchanged."""
        cached = self._parameter_plans.get(target.name)
        if cached is not None:
            return cached
        sources = PARAMETER_SOURCES[target.name][0]
        info = {"sources": list(sources), "values": 0, "rejected": 0}
        try:
            records = {name: self._source_records(name) for name in sources}
        except ParameterSourceMissing as exc:
            self.record_error("%s:params" % target.name, exc)
            plan = []
        else:
            values, rejected = parameter_values(target.name, records)
            info.update(values=len(values), rejected=rejected)
            plan = parameter_slices(
                target.name, values,
                as_of=(assembly_build_date(self.types, self.spike_result)
                       if target.name == "ItemAssembliesCanBuild" else None))
        self.parameter_info[target.name] = info
        self._parameter_plans[target.name] = plan
        return plan

    def dataext_owners(self):
        """The OwnerID set for this run: `0` and every owner the stored
        DataExtDef records name. `0` alone when there are none to read."""
        try:
            return dataext_owner_ids(self.store.ndjson_records("DataExtDef"))
        except (OSError, ValueError):
            return PUBLIC_OWNERS

    def plan(self, target, version=None):
        """[(slice label, filter XML)] for a target, every label checked.

        The check is one call at this single exit, so a return path added to
        `_plan` cannot escape it (see slice_label): a label that is not a
        manifest key refuses the plan before the type's first request, rather
        than raising out of `write_manifest` after the type's records are
        already on disk.
        """
        return checked_slice_plan(self._plan(target, version))

    def _plan(self, target, version=None):
        """[(slice label, filter XML)] for a target.

        `version` is the qbXML version the slices will be read at, because
        TxnDeleted's value list depends on it (txn_del_types). The labels
        never do, so a caller that only wants the plan's shape can leave it
        out.

        A sliced type with no spike date of its own falls back to the run's
        OVERALL span, not to no filter at all. `spike_dates` reads only the
        spike's cross-type `TransactionQuery` tally, and that tally omits some
        sliced types -- the five payroll transactions and the non-payroll
        ones counted with them -- so for them `known` is empty however
        complete the baseline is. The payroll family is the expensive case:
        `PayrollTxnQueryRq` carries no `iterator` attribute (see
        qbxmlops180.xsd), so an unfiltered request is bounded by
        nothing at all -- on a file with paychecks the whole payroll history
        comes back in one response, is held in memory, is parsed whole, and a
        failure loses the type as a single slice error. (`PayrollTxnFilter`
        does declare `MaxReturned`, but without an iterator a page size can
        only truncate the answer silently, which is why `page_size` stays
        None and the date window is the only honest bound.)

        A borrowed span is a guess about one type made from other types'
        dates, so it can be too narrow -- and a truncation must be loud. It
        is, but only on one condition, which is why the span is borrowed ONLY
        when that condition holds: the spike must have a NUMBER for this
        type. Then anything the span cuts off comes back as a plain count
        mismatch in reconcile() and fails the run, and that is the normal
        case -- every type the tally omits is in `spike.COUNT_TARGETS`, and
        a baseline counts all five payroll types.

        When the spike has no number for it -- the type is absent from the
        baseline (an older spike result that did not count it yet), or its
        count came back null because the spike's own query errored -- nothing
        can detect a truncation: `reconcile()` marks it `no_baseline`, which
        is the one excusing note, so a short read would be excused and the run
        would exit 0. There the unfiltered read stays, deliberately: it is
        complete, and its own failure mode (an unbounded response on a huge
        type) is an error entry with no status code, which is `unexpected` and
        fails the run. Loud-and-maybe-unfinishable beats silent-and-short,
        which is the same rule that put `TxnDate` ahead of `PayrollDate`
        above.
        """
        if target.params:
            return self.parameter_plan(target)
        if target.date_filter:
            return self._dated_plan(target)
        if target.family not in SLICED_FAMILIES:
            if target.name == FORM1099_TYPE:
                return form1099_slices()
            plan = [("all", target_filters(target, version or self.version))]
            plan += [(label, filters) for label, filters, _o
                     in SLICE_VARIANTS.get(target.name, ())]
            return plan + self.gap_variants(target)
        first = self.args.from_year
        last = self.args.to_year
        known = self.spike_dates.get(target.name)
        if not known and self.baseline_counts.get(target.name) is not None:
            known = overall_years(self.spike_dates)
        if first is None and known:
            first = known[0] - SLICE_WIDEN_YEARS
        if last is None and known:
            last = known[1] + SLICE_WIDEN_YEARS
        if first is None or last is None or last < first:
            # No date of its own and no number to check a borrowed span
            # against (or no date anywhere at all): scan unsliced.
            return [("all", "")]
        return year_slices(first, last)

    def _dated_plan(self, target):
        """The cross-type TransactionQuery's slices (`transaction_slices`).

        Its span is the spike's own tally, which IS a TransactionQuery, so
        the dates are this request's own; the open-ended `before` and `after`
        slices make the plan a partition of every date, so nothing depends
        on the span being wide enough. A year window the operator set is
        honoured exactly, without the open ends (that run is a restriction).
        Without any span the request is read unsliced: it declares the
        iterator, so an unsliced read is still paged."""
        first, last = self.args.from_year, self.args.to_year
        windowed = first is not None or last is not None
        span = overall_years(self.spike_dates)
        if first is None and span:
            first = span[0] - SLICE_WIDEN_YEARS
        if last is None and span:
            last = span[1] + SLICE_WIDEN_YEARS
        if first is None or last is None or last < first:
            return [("all", target.filters)]
        return transaction_slices(first, last, open_ends=not windowed,
                                  base=target.filters)

    # -- one slice ------------------------------------------------------
    def _read_slice(self, target, label, filters, version, use_iterator,
                    budget):
        """One slice through one iterator (or one plain query).

        Each page is written to raw/ and appended to the slice's NDJSON part
        before the caller updates the checkpoint.
        """
        session = self.holder.session()
        session.qbxml = version
        rs_tag = query_name(target) + "QueryRs"
        writer = self.store.open_part(target.name, label)
        raw, records, pages, empty = [], 0, 0, 0
        truncated = False
        iterator_id = None
        committed = False
        try:
            while True:
                iterator = None
                if use_iterator:
                    iterator = "Continue" if iterator_id else "Start"
                body = request_body(
                    target, iterator=iterator, iterator_id=iterator_id,
                    filters=filters, use_iterator=use_iterator,
                    owners=self.owner_ids)
                # A subscription query is a member of another container and
                # goes out through ProcessSubscription (qbxml.send_for).
                text = session.send_for(query_name(target),
                                        qbxml.envelope_for(
                                            query_name(target), version,
                                            body))
                rs = parse_response(text, rs_tag,
                                    reports.SCHEMA_VOCABULARY)
                if rs.status_code not in (0, 1):
                    raise QBStatus(rs.status_code, rs.message)
                pages += 1
                # A page arrived: progress, so the stall clock starts again
                # (a type read over many pages is not one long silence).
                self.stall.beat()
                raw.append(self.store.write_raw(target.name, label, pages, text))
                page = records_of(rs)
                if budget is not None and len(page) > budget - records:
                    page = page[:max(budget - records, 0)]
                    truncated = True
                writer.write(page)
                records += len(page)
                empty += sum(1 for record in page if record_is_empty(record))
                remaining = rs.remaining or 0
                if (use_iterator and rs.status_code == 0
                        and rs.remaining is None
                        and len(rs.rets) >= (target.page_size or 0)):
                    # The iterator was ignored and this page is capped: read
                    # the slice again as one plain query instead of losing
                    # whatever did not fit.
                    raise IteratorIgnored(
                        "iterator ignored with a full page")
                iterator_id = rs.iterator_id or iterator_id
                if rs.status_code == 1 or remaining <= 0 or truncated:
                    if remaining > 0 and use_iterator:
                        session.stop_iterator(query_name(target),
                                              iterator_id)
                    break
                if not iterator_id:
                    raise QBError("iterator returned no iteratorID")
            writer.commit()
            committed = True
        finally:
            if not committed:
                writer.discard()
        result = {
            "status": "done", "records": records, "pages": pages,
            "raw": raw, "truncated": truncated,
            "method": "iterator" if use_iterator else "plain",
            # The version this slice was really read at: a type can start at
            # the host's version and finish at the 13.0 fallback, and the
            # raw pages are only provenance if the manifest says which
            # version produced them.
            "qbxml_version": version,
        }
        if empty:
            result["records_empty"] = empty
        return result

    def _slice_with_retries(self, target, label, filters, version, budget):
        """The slice, retried on a dead session (up to MAX_SLICE_ATTEMPTS)
        and re-read plainly when an iterator is ignored.

        The stall watch names this slice for exactly as long as the attempts
        run -- `StallWatch.request` is a `with` block, so the key cannot
        outlive the request on ANY exit: a return, a parse error handed up
        for the version fallback, a `QBStatus`, a `CompanyFileChanged`.
        Patching each exit with its own `done()` would leave some of them
        uncovered.
        """
        with self.stall.request("%s:%s" % (target.name, label)):
            return self._slice_attempts(target, label, filters, version,
                                        budget)

    def _slice_attempts(self, target, label, filters, version, budget):
        use_iterator = target.iterator
        attempts = 0
        last = None
        while attempts < MAX_SLICE_ATTEMPTS:
            attempts += 1
            # A retry after a dead session: the clock still runs from
            # `start()`, so a slice that keeps failing slowly is reported as
            # one silence. (The blocked call itself is reported by the watch
            # thread while it is still blocked; this is the main thread's
            # own look, which needs no thread to be right.)
            self.stall.tick()
            self.store.clear_raw(target.name, label)
            try:
                return self._read_slice(target, label, filters, version,
                                        use_iterator, budget)
            except IteratorIgnored as exc:
                if not use_iterator:
                    raise
                use_iterator = False
                last = exc
            except QBStatus:
                raise  # a result, not a transport failure
            except SessionEnded:
                # Not a transport failure either: reopening is exactly what
                # just refused, so retrying it only costs COM sessions.
                raise
            except QBError as exc:
                if is_parse_error(exc):
                    raise
                last = exc
                # Whatever the watch saw belongs to this failure; read it so
                # it cannot be blamed on a later request.
                self.stall.take_crash()
                if target.name in qbxml.SUBSCRIPTION_TYPES:
                    # A COM error from ProcessSubscription is that
                    # request's own answer, not a dead session: a reopen
                    # cannot make it succeed and only costs BeginSession
                    # cycles. It becomes this slice's error entry, which
                    # fails the run.
                    raise
                # The session is gone: open a new one on the ACCEPTED company
                # file and restart this slice. A record page is one iterator
                # page of 100-500 records, so the identical re-read is the
                # record path's rule; a reopen that cannot succeed ends the
                # run (`SessionLost`) instead of being swallowed and tried
                # again per slice.
                self._reopen()
        raise last if last is not None else QBError("slice could not be read")

    # -- one type -------------------------------------------------------
    def run_type(self, target):
        started = time.monotonic()
        plan = self.plan(target)
        entry = {
            "family": target.family,
            "records": 0,
            "seconds": 0.0,
            "qbxml_version": self.version,
            "qbxml_fallback": None,
            "planned_slices": [label for label, _ in plan],
            "slices": {},
        }
        if target.params:
            # Counts only: which types the references came from, how many
            # there were, how many candidates were not a ListID.
            entry["parameters"] = dict(self.parameter_info.get(
                target.name) or {})
        if target.owner_id:
            entry["owner_ids"] = len(self.owner_ids)
        self.types[target.name] = entry
        previous = self.previous_types.get(target.name) or {}
        previous_slices = previous.get("slices") or {}
        if target.params and previous and (
                previous.get("planned_slices") != entry["planned_slices"]):
            # A parameterised slice is labelled by its ordinal, so a label
            # means the same record only while the plan is the same plan.
            # The source records do not change inside a root, so this is a
            # guard and not a path a normal resume takes: if the plan differs,
            # nothing earlier is trusted and every slice is read again.
            done = self._done(target)
            done["done_slices"] = []
            done["records"] = 0
        for label in self._done(target)["done_slices"]:
            # The one label on this path that `plan()` did not just make: it
            # comes out of `checkpoint.json`, i.e. off disk, and it becomes a
            # key of `manifest.types.<Type>.slices` all the same. Checked
            # here so a root whose checkpoint holds a label the manifest
            # refuses fails at the start of the type with that label named,
            # instead of in the middle of the run (see slice_label).
            carried = sanitized_slice_entry(
                previous_slices.get(slice_label(label)))
            if carried:
                entry["slices"][label] = carried
        versions = [self.version]
        if self.version != FALLBACK_QBXML:
            versions.append(FALLBACK_QBXML)
        # A company-file change ends the run, but this type's own bookkeeping
        # (the concat below) still has to happen, so that what reached disk
        # before the abort is consistent and a --resume continues from it.
        # Hence: remember it, finish the bookkeeping, then re-raise.
        aborted = None
        for index, version in enumerate(versions):
            entry["qbxml_version"] = version
            try:
                # Re-planned per version: the labels are identical (so
                # planned_slices above still describes it) but TxnDeleted's
                # value list is only valid at some versions, and a drop to
                # FALLBACK_QBXML has to drop the 18.0-only values with it.
                parse_failure = self._run_slices(
                    target, entry, self.plan(target, version), version)
            except SessionEnded as exc:
                aborted = exc
                break
            if parse_failure is None:
                break
            lower = versions[index + 1] if index + 1 < len(versions) else None
            entry["qbxml_parse_error"] = {
                "version": version,
                "statusCode": parse_failure.get("statusCode"),
                "message": parse_failure.get("message"),
            }
            if lower is None:
                # Already at the fallback version: this is a real error.
                self.errors.append(dict(parse_failure))
                break
            entry["qbxml_fallback"] = lower
        done = self._done(target)
        entry["records"] = done["records"]
        # Empty Rets, from the done slices' own counts (a resume carries
        # them over with the slice).
        empty = sum(item.get("records_empty") or 0
                    for item in entry["slices"].values()
                    if isinstance(item, dict) and item.get("status") == "done"
                    and isinstance(item.get("records_empty"), int))
        if empty:
            entry["records_empty"] = empty
        else:
            entry.pop("records_empty", None)
        # Plan order, not the order the slices happened to complete in, so a
        # resumed run concatenates exactly like an uninterrupted one.
        finished = set(done["done_slices"])
        entry["json"] = self.store.concat(
            target.name, [label for label, _ in plan if label in finished])
        entry["seconds"] = round(time.monotonic() - started, 3)
        self.store.write_checkpoint(self.checkpoint)
        if aborted is not None:
            raise aborted
        return entry

    def _run_slices(self, target, entry, plan, version):
        """Read every slice that is not already done. Returns the error entry
        of a parse failure (so the caller can drop to a lower qbXML version),
        else None."""
        done = self._done(target)
        for label, filters in plan:
            if label in done["done_slices"]:
                continue
            budget = None
            if self.args.limit is not None:
                budget = self.args.limit - done["records"]
                if budget <= 0:
                    entry["slices"][label] = {
                        "status": "skipped", "method": None, "records": 0,
                        "pages": 0, "seconds": 0.0, "truncated": True,
                        "qbxml_version": version, "raw": [],
                    }
                    continue
            started = time.monotonic()
            try:
                result = self._slice_with_retries(
                    self.slice_target(target, label), label, filters,
                    version, budget)
            except SessionEnded:
                # Ends the run (run() catches it and records one entry), so
                # it is not a per-slice error: a plan can hold hundreds of
                # slices and dozens of report requests, and recording each
                # one -- with a manifest rewrite each time -- would bury the
                # single fact that matters under hundreds of identical
                # entries.
                raise
            except QBError as exc:
                step = "%s:%s" % (target.name, label)
                failure = error_entry(step, exc)
                entry["slices"][label] = {
                    "status": "error", "method": None, "records": 0,
                    "pages": 0, "seconds": round(time.monotonic() - started, 3),
                    "truncated": False, "qbxml_version": version, "raw": [],
                }
                if is_parse_error(exc):
                    return failure
                self.errors.append(failure)
                self.write_manifest(partial=True)
                continue
            result["seconds"] = round(time.monotonic() - started, 3)
            entry["slices"][label] = result
            done["done_slices"].append(label)
            done["records"] += result["records"]
            entry["records"] = done["records"]
            # The manifest goes first, so that done_slices is always a subset
            # of the slices the manifest describes. Killed in the gap between
            # the two writes, the slice is simply read again on --resume; the
            # other order would mark it done while its page list and sha256s
            # were never written, and that proof cannot be reconstructed.
            self.write_manifest(partial=True)
            self.store.write_checkpoint(self.checkpoint)
            self.printer.slice(target.name, label, result["records"],
                               result["seconds"])
        return None

    # -- the whole run --------------------------------------------------
    def negotiate_version(self):
        """The highest qbXML version the host reports, unless --qbxml pinned
        one. A higher version returns more fields, which is the point.

        The host is read either way, because its product name and supported
        versions belong in the manifest.

        The rule itself is `spike.negotiate_qbxml`, shared with the spike on
        purpose: the spike's counts are this extraction's baseline, and two
        copies of this rule could drift into counting at one version and
        extracting at another.
        """
        self.printer.section("host")
        try:
            self.host = spike.step_host(self.holder.session())
        except QBError as exc:
            self.record_error("host", exc)
        return spike.negotiate_qbxml(self.host, self.args.qbxml)

    def run(self):
        self.started_at = _now()
        self.started = time.monotonic()
        # The stall watch's thread runs for the reading phases only:
        # `finish()` stops it before the first summary line.
        self.stall.begin()
        self.store.prepare()
        # The checkpoint exists from the start, so even a run that fails on
        # its first slice leaves a root that --resume understands.
        self.store.write_checkpoint(self.checkpoint)
        self.version = self.negotiate_version()
        selected = self.targets()
        attachments = None
        # A resumed root (or one DataExtDef is not selected for) already
        # holds the definitions; a fresh root answers `0` alone until
        # DataExtDef has been read, which is the first record type.
        self.owner_ids = self.dataext_owners()
        try:
            for target in selected:
                if target.name == "Company":
                    self.printer.section("company")
                self.run_type(target)
                if target.name == "DataExtDef":
                    self.owner_ids = self.dataext_owners()
                self.write_manifest(partial=True)
            self.reports = self.run_reports(
                *report_period({"types": self.types}, self.spike_result))
            self.write_manifest(partial=True)
            # The report plan runs beside the ten basic reports rather than
            # instead of them: the ten go out with their own window and no
            # stated basis, so their figures stay comparable from both sides.
            # The duplication is deliberate: it is how the cross-check works.
            self.run_report_plan(progress=lambda: self.write_manifest(
                partial=True))
            self.write_manifest(partial=True)
            attachments = self.run_attachments()
        except SessionEnded as exc:
            # The one failure that ends the run instead of being recorded per
            # target: QuickBooks has another company file open, so every
            # remaining target, every report and the attachment walk would
            # fail or read from the wrong place. One error entry, no reports,
            # no attachment walk; the reconciliation below then shows the
            # types that never ran, and the exit code is 1.
            self.record_error("session", exc)
            if isinstance(exc, SessionLost):
                self.printer.session_lost(
                    self.stall.root,
                    getattr(self.holder, "service_stopped", False),
                    getattr(self.holder, "service_pending", None))
        return self.finish(self.write_manifest(attachments=attachments))

    def run_reports_only(self):
        """Add the report queries and the reconciliation to an existing
        extract root, without re-reading one record.

        The extraction's own manifest is kept as it is: this run replaces
        the verdict — `reports`, `reconcile`, `error_classes` and
        `unverified` — and nothing else, so the
        provenance of the records — slices, page sha256s, timings, the
        arguments that produced them — is never rewritten by a later reports
        run. The reports are read at the qbXML version the extraction used,
        so the two halves of the root describe the same QuickBooks.
        """
        manifest = self.store.load_manifest()
        previous = manifest.get("qbxml_version")
        self.stall.begin()
        if self.args.qbxml:
            self.version = self.args.qbxml
        elif isinstance(previous, str) and QBXML_VERSION_RE.match(previous):
            self.version = previous
        else:
            self.version = self.negotiate_version()
        # The record phase's errors are the extraction's and are kept. A
        # REPORT error of an earlier invocation is not: this invocation asks
        # the ten basic reports again and walks the plan again, re-asking
        # every slice the sidecar does not describe as this invocation's
        # request, so a report error that still stands is recorded again --
        # per type by this run, and per slice by `report_slices_errored` from
        # the sidecar's latest line. Carrying the old entries would make a
        # `--reports-only` that re-asked and answered every broken slice exit
        # 1 on the errors it had just repaired.
        self.errors = [error for error in manifest.get("errors") or []
                       if isinstance(error, dict)
                       and not str(error.get("step") or "").startswith(
                           "report:")]
        for error in self.errors:
            # A root written before the known-gap list existed has error
            # entries without a class; stamp them, so the file a reader opens
            # says the same thing the summary line does.
            error.setdefault("class", error_class(error.get("step"),
                                                  error.get("statusCode")))
        try:
            # Kept on the Extractor as well as in the manifest, because
            # `absent_column_capabilities()` reads it: these ten go out
            # before the plan, and a 3262 among them is a measurement of
            # this company file's payroll subscription that the probe can
            # use instead of spending a request to learn it again.
            # `write_manifest()` is not called on this path, so the root's
            # own manifest is still what gets written.
            self.reports = self.run_reports(
                *report_period(manifest, self.spike_result))
            manifest["reports"] = self.reports

            def progress():
                """The periodic write of a --reports-only run.

                It writes the root's OWN manifest with the report sections
                replaced, never a freshly built one: `write_manifest()` would
                rebuild `types`, `arguments` and the slice provenance from
                this run, which read no record at all.
                """
                manifest["report_types"] = self.report_types
                manifest["report_plan"] = self.report_run
                manifest["unverified"] = in_flight_unverified(
                    manifest, self.unverified)
                manifest["errors"] = self.errors
                self.store.write_manifest(manifest)

            self.run_report_plan(progress=progress)
        except SessionEnded as exc:
            # The same rule as `run()`: a refused reopen ends the phase at one
            # error entry instead of turning every remaining report into its
            # own. Without this the exception would leave `main()` as a
            # traceback, because nothing above catches a QBError here.
            self.record_error("session", exc)
            if isinstance(exc, SessionLost):
                self.printer.session_lost(
                    self.stall.root,
                    getattr(self.holder, "service_stopped", False),
                    getattr(self.holder, "service_pending", None))
        manifest["report_types"] = self.report_types
        manifest["report_plan"] = self.report_run
        manifest["unverified"] = list(self.unverified)
        manifest["errors"] = self.errors
        return self.finish(manifest)

    # -- reports --------------------------------------------------------
    def run_reports(self, from_date, to_date):
        """Every planned report, each one written whatever the others do.

        A report QuickBooks refuses (not available in this edition, a period
        or fiscal year it will not accept, a payroll subscription it does not
        have) is a recorded result and the run goes on; only a report that
        breaks the session is an error entry.

        The one failure that is not per report is a refused reopen
        (`CompanyFileChanged`): QuickBooks has another company file open, so
        every remaining report would describe the wrong file. It is re-raised
        -- `_run_slices` does, and `run()` ends the run on a refused reopen
        with no attachment walk; a handler that caught it as a `QBError`
        would turn the remaining reports into N error entries.
        """
        self.printer.section("reports")
        reports = {}
        for report in report_plan(from_date, to_date):
            started = time.monotonic()
            entry = {
                "status": report_status("skipped"), "request": report.request,
                "type": report.type_value, "from": from_date, "to": to_date,
                "fiscal_year": report.fiscal_year,
                "qbxml_version": self.version, "rows": 0, "raw": [],
            }
            if report.fiscal_year is not None:
                # The fiscal year is the period of a budget report; carrying
                # the extraction's date range next to it would read as a
                # second, contradictory window.
                entry["from"] = entry["to"] = None
            if self.args.only:
                # A targeted run reads part of one type; the reports describe
                # the whole company file. `--reports-only` adds them later.
                entry["message"] = ("skipped: --only run, the reports cover "
                                    "the whole company file")
            elif from_date is None or to_date is None:
                entry["message"] = ("skipped: no extraction period could be "
                                    "determined, and inventing one would "
                                    "make the figures unusable as a check")
            else:
                try:
                    with self.stall.request(report_key(report)):
                        entry.update(self._legacy_attempts(report, from_date,
                                                           to_date))
                except QBStatus as exc:
                    entry["status"] = report_status("refused")
                    entry["statusCode"] = exc.status_code
                    entry["message"] = exc.status_message
                except SessionEnded:
                    raise
                except QBError as exc:
                    entry["status"] = report_status("error")
                    entry["message"] = _message(exc)
                    if isinstance(exc, ColumnMapBroken):
                        # The counts, and the raw page as the evidence;
                        # `json` stays absent because none was written.
                        entry["message"] = exc.detail
                        entry["raw"] = exc.raw
                    self.record_error("report:" + report_key(report), exc)
            entry["seconds"] = round(time.monotonic() - started, 3)
            reports[report_key(report)] = entry
            # The type name and the status go through the Printer's own
            # checks; a budget report's year rides in the slice-label slot,
            # which allows digits, so the line says which year it was.
            label = entry["status"] if report.fiscal_year is None else (
                "%s_%04d" % (entry["status"], int(report.fiscal_year)))
            self.printer.slice(report.type_value, label,
                               entry["rows"], entry["seconds"], unit="rows")
        return reports

    def _legacy_attempts(self, report, from_date, to_date):
        """One of the ten basic reports, with the plan's reopen.

        A transport failure reopens the session exactly as
        `_planned_attempts` does, and the same evidence decides what happens
        to THIS report: a session that was already dead before it went out
        (`StallWatch.take_crash` -> `(True, None)`) never ran it, so it is
        asked again as it was; otherwise it is the suspect and is not resent
        (none of the ten can be split), so the failure is this report's error
        entry, and the next report goes out on the reopened session. A reopen
        that cannot succeed ends the run (`SessionEnded`)."""
        attempts, last = 0, None
        while attempts < MAX_SLICE_ATTEMPTS:
            attempts += 1
            self.stall.tick()
            try:
                return self._read_report(report, from_date, to_date)
            except (QBStatus, SessionEnded, ColumnMapBroken):
                raise
            except QBError as exc:
                if is_parse_error(exc):
                    raise
                last = exc
                seen, in_flight_key = self.stall.take_crash()
                self._reopen()
                if seen and in_flight_key is None:
                    continue
                raise
        raise last if last is not None else QBError("report was not read")

    def _read_report(self, report, from_date, to_date):
        session = self.holder.session()
        session.qbxml = self.version
        text = session.send(envelope(
            self.version, report_body(report, from_date, to_date)))
        rs = parse_response(text, report.request + "QueryRs",
                            reports.SCHEMA_VOCABULARY)
        if rs.status_code not in (0, 1):
            raise QBStatus(rs.status_code, rs.message)
        raw = [self.store.write_raw("reports", report_key(report), 1, text)]
        ret = rs.rets[0] if rs.rets else None
        payload, _check = self._checked_payload(ret, raw)
        return {
            "status": report_status("done"), "statusCode": rs.status_code,
            "message": rs.message, "raw": raw,
            "json": self.store.write_report(report_key(report), payload),
            "num_rows": _report_int(ret, "NumRows"),
            "num_columns": _report_int(ret, "NumColumns"),
            "rows": count_rows(ret),
        }

    # -- reports: the plan (R5 probe, fiscal-year verification, sub-slicing,
    #    request cap) ------------------------
    def company_first_month(self):
        """(month name, where it came from) for the fiscal calendar.

        `Company.FirstMonthFiscalYear` as the extraction itself read it, so
        the grid is this company file's own answer and not a constant. A root
        with no Company record (a `--reports-only` run on a root that holds
        only a manifest) falls back to an ASSUMED first month (January, the
        calendar year), and the manifest says which of the two was used
        (`assumed_default`). The fallback is safe because it is not the
        guard: the fiscal-year verification reads QuickBooks' own subtitle
        for a fiscal year and refuses the whole plan when it disagrees, so a
        wrong first month is loud rather than silent.
        """
        assumed = report_requests.FIRST_MONTH_FISCAL_YEAR_ASSUMED
        try:
            with open(self.store.json_path("Company"), encoding="utf-8") as h:
                line = h.readline()
        except OSError:
            return assumed, ASSUMED_FIRST_MONTH_SOURCE
        try:
            record = json.loads(line)
        except ValueError:
            return assumed, ASSUMED_FIRST_MONTH_SOURCE
        data = record.get("data") if isinstance(record, dict) else None
        value = (data or {}).get(report_requests.FIRST_MONTH_FIELD) \
            if isinstance(data, dict) else None
        if isinstance(value, str) and \
                value.strip() in report_requests.MONTH_NUMBERS:
            return value.strip(), "company_record"
        return assumed, ASSUMED_FIRST_MONTH_SOURCE

    def report_calendar(self, month_name=None):
        """This run's fiscal-year grid: `report_calendar` with its own
        arguments and its own baseline, so the pre-flight in `main()` and the
        phase here cannot derive two different grids."""
        return report_calendar(
            self.spike_result if isinstance(self.spike_result, dict) else {},
            self.args.from_year, self.args.to_year, month_name)

    def record_report_error(self, report_type, exc, status_code=None):
        """One error entry per report TYPE and cause, not per slice.

        A refused reopen is one entry for the same reason: on this plan a
        poisoned type can be hundreds of slices, and as many identical error
        entries would bury the one fact that matters. The per-slice evidence is
        in the sidecar and the count is on the summary line (`errored
        reports`), so nothing is lost -- and the error list stays something a
        human reads. Two different causes on one type still get one entry each.
        """
        step = "report:" + str(report_type)
        signature = (step, status_code, _message(exc))
        if signature in self._report_errors:
            return
        self._report_errors.add(signature)
        self.record_error(step, exc, status_code=status_code)

    def _send_report(self, planned, body, store, attempts, name=None):
        """One report request, sent; nothing is written until it is whole.

        `name` is what the response is stored under
        (`ReportPhase.storage_name`): the slice's key, or a shape name
        when the key's file holds a response of another shape."""
        session = self.holder.session()
        session.qbxml = self.version
        name = name or planned.key
        if store:
            # Sub-slicing: whatever a failed attempt left behind is dropped
            # before the next one writes, so a partial slice can never sit next
            # to its sub-slices (the rule `Store.concat` already applies to
            # records). Only this shape's own files -- never another shape's.
            self.store.clear_report(name)
        text = session.send(envelope(self.version, body))
        # The vocabulary is what keeps a 3151/3152's element name alive
        # long enough to be acted on: `parse_response` redacts before
        # `QBStatus` exists, so without it the fact would be thrown away.
        rs = parse_response(text, planned.request[:-2] + "Rs",
                            reports.SCHEMA_VOCABULARY)
        if rs.status_code not in (0, 1):
            raise QBStatus(rs.status_code, rs.message)
        ret = rs.rets[0] if rs.rets else None
        raw = []
        if store:
            # Before the check: a broken response's raw page is the evidence
            # of the fault and is kept even though its JSON never is.
            raw = [self.store.write_raw("reports", name, 1, text)]
        payload, check = self._checked_payload(
            ret, raw, planned.columns,
            blank=planned.report_type not in self._no_blank_types)
        out = {
            "statusCode": rs.status_code, "message": rs.message,
            "rows": count_rows(ret), "num_rows": _report_int(ret, "NumRows"),
            "num_columns": _report_int(ret, "NumColumns"),
            # The DataRows alone, from the column map already computed.
            "data_rows": check.data_rows,
            # Did the answer name the window asked
            # (None for every type but the event-dated ones).
            "window_check": report_requests.modified_window_check(
                planned, payload),
            "col_desc": count_col_desc(ret), "attempts": attempts,
            "qbxml_version": self.version, "payload": payload,
            # Popped by every caller that copies `out` into a sidecar line;
            # R5's probe reads it (`ProbeAnswer`).
            "column_map": check,
        }
        if store:
            out["raw"] = raw
            out["json"] = self.store.write_report(name, payload)
        return out

    @staticmethod
    def _checked_payload(ret, raw, requested=(), blank=True):
        """(payload, `crosscheck.ColumnMap`) of one report response.

        `requested` is the `IncludeColumn` set the request carried, empty for
        QuickBooks' default layout: a response to a non-empty set must
        declare exactly it plus `Blank`.

        **The one place a report response becomes labelled data**, for both
        report paths -- the ten basic reports (`_read_report`) and the plan,
        its fiscal-year verification and R5's probe (`_send_report`). Every
        stored `reports/<key>.json` and therefore every cross-check is behind
        it: a response whose column map does not hold raises `ColumnMapBroken`
        here, before a caller can write its JSON, and carries the raw page
        that was already written (`raw`) so the evidence stays referenced.
        """
        payload = None
        if ret is not None:
            payload = {"ret": ret.tag, "data": to_json(ret)}
        check = crosscheck.payload_column_map(payload, requested, blank)
        if not check.ok:
            raise ColumnMapBroken(check, raw)
        return payload, check

    def _read_planned(self, phase, planned, store=True):
        """One planned report, counted against the cap; a dead session is
        reopened and the request is re-asked only when it never ran
        (`_planned_attempts`).


        The body is built once, before the first request is counted: a plan
        that cannot be built (an empty accepted column set on a request whose
        `IncludeColumn` is required) raises `PlanError` here without spending
        a request, and the caller records it as an error entry.
        """
        body = report_requests.request_body(planned)
        # The key lives exactly as long as the attempts: left set when
        # `spend()` raises `ReportCapReached` on the cap, it would make the
        # attachment walk that follows a capped report phase print a false
        # "<last report key> in flight -- kill this run".
        with self.stall.request(planned.key):
            return self._planned_attempts(phase, planned, body, store)

    def _planned_attempts(self, phase, planned, body, store):
        """The attempts at one report request.

        A transport failure means the session is gone, and the question that
        decides what happens next is WHEN it went:

          * **during this request** -- the request was handed to QuickBooks on
            an open session and QuickBooks did not answer it. That is what a
            crash looks like (`Unrecoverable Error 30674 10300`), and the
            request is the suspect: resending it to a reopened session would
            crash QuickBooks again, up to MAX_SLICE_ATTEMPTS times for one
            large response. So the session is reopened and
            `SessionDied` goes up, and `_run_planned` asks the slice again
            ONE RUNG SMALLER.
          * **before this request** -- the watch thread saw QuickBooks' crash
            dialog while NO request was in flight (`StallWatch.take_crash`),
            so this request reached a QuickBooks that had already died and
            never ran. Asking it again on the reopened session is safe.

        Without that evidence (another locale's dialog title, the watch off,
        a death that shows no dialog) the failure counts as "during": the
        wrong guess there costs one split, the opposite wrong guess costs a
        crash. A reopen that cannot succeed ends the run (`SessionLost`).
        """
        attempts, last = 0, None
        while attempts < MAX_SLICE_ATTEMPTS:
            attempts += 1
            # See `_slice_with_retries`: the main thread's own look on a retry.
            self.stall.tick()
            phase.spend()
            try:
                return self._send_report(
                    planned, body, store, attempts,
                    name=phase.storage_name(planned) if store else None)
            except (QBStatus, SessionEnded, ColumnMapBroken):
                # A broken column map is an ANSWER: the session is
                # alive and resending the request would only fetch the same
                # mislabelled response again.
                raise
            except QBError as exc:
                if is_parse_error(exc):
                    raise          # sub-slicing's trigger, not transport
                last = exc
                seen, in_flight_key = self.stall.take_crash()
                already_dead = seen and in_flight_key is None
                try:
                    self._reopen()
                except SessionEnded as ended:
                    # The run ends here; `_run_planned` still records this
                    # slice as a split parent first, so the resume asks it
                    # smaller rather than identically.
                    ended.died_during = not already_dead
                    raise
                if already_dead:
                    continue
                raise SessionDied(exc) from None
        raise last if last is not None else QBError("report was not read")

    def retry_refused(self, recorded):
        """True when `--retry-refused` may ask this recorded slice again.

        Four conditions, and every one of them is read off the RECORDED line
        rather than decided here:

          * the flag is on -- nothing is ever re-asked by default, because a
            resume that silently re-asked refusals would spend the cap on
            answers it already has;
          * the line's status is `refused`. A `done` slice is never touched
            (its report is on disk and its raw page is the proof of it) and
            an `error` slice is the transport's business, not the plan's;
          * its status code is one whose cause is OUR request
            (`RETRY_REFUSED_CODES`, read from `reports.REFUSAL_CODE_CLASSES`).
            A 3250 is the company file's own feature state, so re-asking it
            could only reproduce the same answer;
          * the line is not itself a retry. This is the no-loop guarantee,
            and it is deliberately a property of the line and not of a
            counter in this process: a slice refused a second time carries
            `retried`, so no later invocation re-asks it either. A refusal
            measured twice is a measured refusal, and the second measurement
            is where the matter rests.
        """
        if not getattr(self.args, "retry_refused", False):
            return False
        if recorded.get("status") != _REFUSED_STATUS or recorded.get("retried"):
            return False
        code = recorded.get("statusCode")
        return (isinstance(code, int) and not isinstance(code, bool)
                and code in RETRY_REFUSED_CODES)

    def _slice_line(self, planned, depth, parent, grain, retry_of=None):
        """The part of a sidecar line that does not depend on the answer."""
        subcolumns = any(child == _SUBCOLUMN_CHILD
                         for child, _value in planned.children)
        line = {
            "key": planned.key, "type": planned.report_type,
            "enumeration": planned.enumeration, "request": planned.request,
            "scheme": planned.scheme, "label": planned.label,
            "basis": planned.basis,
            "variant": REPORT_VARIANTS[1] if subcolumns else REPORT_VARIANTS[0],
            "columns": len(planned.columns), "from": planned.from_date,
            "to": planned.to_date, "fiscal_year": planned.fiscal_year,
            "date_axis": report_requests.date_axis(planned),
            "qbxml_version": self.version, "depth": int(depth),
            # Every line carries every key, so a reader of the sidecar never
            # has to tell "absent" from "null".
            "split_of": parent, "split_grain": grain, "split_reason": None,
            "split_into": None, "statusCode": None, "message": None,
            "retried": None, "retry_of_status": None, "retry_of_code": None,
            "refused_elements": [], "learned": [],
            # The children this request carried, as
            # `child=value` (its basis included), so a later lesson can be
            # checked against what an ANSWERED slice really sent.
            "sent": sorted("%s=%s" % pair
                           for pair in sent_children(planned).items()),
            "rows": None, "num_rows": None, "num_columns": None,
            "data_rows": None, "window_check": None,
            "col_desc": None, "attempts": None, "seconds": None,
            # Empty rather than null for the two structured ones: the schema
            # wants a list and an object there, and "nothing was stored" is
            # exactly what an empty one says.
            "raw": [], "json": {},
        }
        if retry_of is not None:
            # `--retry-refused`: the first outcome rides on the second line,
            # so a retry that answers `done` does not erase the refusal that
            # justified re-asking it, and `retried` stops any later
            # invocation from asking a third time.
            line.update({"retried": True,
                         "retry_of_status": retry_of.get("status"),
                         "retry_of_code": retry_of.get("statusCode")})
        return line

    def _resume_split(self, phase, planned, recorded, depth, root):
        """A split parent, on a resume: re-plan its ladder.

        A parent is recorded `split` BEFORE its children run, so a kill
        between those two writes leaves a sidecar holding the parent and only
        some of its children. Reading the parent's key as "done" would
        abandon the rest for ever: the periods they covered would be read by
        nothing and the run would still exit 0 -- with an aggregate that
        looks healthier than the complete run's, because `recorded` is simply
        smaller. Nothing else catches it: `split_into` has no other reader,
        `report_aggregates` compares `recorded` with `planned` (and
        `recorded > planned` in the complete case too), `report_plan`'s
        `sub_slices` is per invocation, and the cross-checks cover `Journal`
        and `TrialBalance` only.

        A `split` parent is a slice nothing ever answered, so its CHILDREN
        are the work. They are RECOMPUTED rather than re-asked for:
        `sub_slice_reports` is pure arithmetic over the parent's own period,
        so a resume re-plans exactly the ladder the first run built at the
        cost of no request at all, and each child that is already recorded
        returns on its own line (a child that was itself split recurses the
        same way).

        True when the ladder was re-planned. False when the recorded split is
        NOT the split this code would make -- a different sub-slice count
        than the line's own `split_into`, or no ladder at all: then the parent
        is not trusted, and the caller asks it again as if it had never been
        recorded. That costs one request and leaves a fresh ladder in the
        sidecar, which is the safe direction for a file that cannot be
        re-read.

        The same walk also happens INSIDE one invocation, when a lesson
        makes the runner walk a type again (`run_report_plan`); a parent is
        counted in `resumed_splits` once per invocation, not once per walk.
        """
        children = report_requests.sub_slice_reports(planned, depth,
                                                     root_key=root)
        split_into = recorded.get("split_into")
        if not children or not isinstance(split_into, int) or \
                isinstance(split_into, bool) or len(children) != split_into:
            return False
        if planned.key not in phase.walked_splits:
            phase.walked_splits.add(planned.key)
            phase.resumed_splits += 1
        grain_name = children[0][1]
        self._run_children(phase, children, depth, planned.key, grain_name,
                           root)
        return True

    def _run_children(self, phase, children, depth, parent, grain, root):
        """A split's sub-slices, in order -- and no further once a lesson is
        pending: the siblings still carry the child QuickBooks just refused,
        and the walk that follows the lesson re-plans the parent (its own
        ladder, or a new key when the child was part of it) in the new
        shape, so nothing is skipped by stopping here."""
        for child, _grain in children:
            self._run_planned(phase, child, depth + 1, parent, grain, root)
            if self._pending_lessons:
                return

    # -- what QuickBooks named, learned ---------------------------------
    def _learnable(self, phase, planned, exc):
        """[(child, value), ...] this refusal teaches about `planned`'s type,
        or [] when it teaches nothing.

        Every condition is a fact, never a guess:

          * the code is one of `reports.OUR_REQUEST_CODES` (3151, 3152): a
            statement about the request we built. A refusal that names
            nothing (3262, 3250) is the company file's state and leaves here
            with nothing;
          * QuickBooks NAMED the element (`QBStatus.named_elements`, through
            the phrase and vocabulary gates), and THIS request carried it --
            its basis or one of its fanned-out children. A column is the
            probe's (`IncludeColumn` is not one of them), the type element
            and the period are not ours to drop, and `FiscalYear` is a
            budget request's required stand-in for a period;
          * the child is not REQUIRED by its request, and taking it out still
            leaves a legal plan (`LearnedRefusals.builds_with`);
          * no slice of this type that CARRIED it stands answered `done` in
            this root. QuickBooks having accepted the child on one slice and
            refused it on another is a contradiction, not a lesson: the
            refusal stays, and fails the run, rather than this code choosing
            which of its two answers to believe.

        3151 refuses the ELEMENT, so every value the type still sends goes;
        3152 refuses one VALUE (named in `named_values`), so only that one.
        A child either table already removed can never come back here,
        because no request carries it any more -- it is never "re-learned".
        """
        if not isinstance(exc, QBStatus) or \
                exc.status_code not in reports.OUR_REQUEST_CODES:
            return []
        learned = phase.learned
        entry = learned.entry(planned.report_type)
        if entry is None:
            return []
        declared = reports.REQUEST_CHILDREN.get(planned.request) or {}
        sent = sent_children(planned)
        pairs = []
        for element in exc.named_elements:
            if (element not in sent or element == "FiscalYear"
                    or declared.get(element)):
                continue
            if exc.status_code == 3152:
                values = ([sent[element]] if sent[element] in exc.named_values
                          else [])
            elif element == "ReportBasis":
                values = [str(basis) for basis in entry.bases]
            else:
                values = [str(value) for value in entry.extra.get(element, ())
                          if value is not None]
            pairs.extend((element, value) for value in values
                         if (element, value) not in
                         learned.refused.get(planned.report_type, {}))
        if not pairs:
            return []
        whole = exc.status_code != 3152
        for carried in self._answered_shapes(phase, planned.report_type):
            if carried is None:
                # An answered slice whose shape cannot be recovered (a line
                # written before `sent` was recorded, whose key no plan item
                # spells): it may have carried the child, so nothing is
                # learned -- the refusal stays, loud, rather than this code
                # assuming what that answer was to.
                return []
            for child, value in pairs:
                if child in carried and (whole or carried[child] == value):
                    return []
        if not learned.builds_with(planned.report_type, pairs):
            return []
        return pairs

    def _answered_shapes(self, phase, report_type):
        """{child: value} of every slice of this type the root holds
        answered `done` -- EVERY sidecar line, sub-slices and earlier
        invocations included (but not a superseded child of a repaired
        position, `superseded_sub_slice`), and during the probe as well, so
        any answered slice can contradict a lesson. Read from the line's own
        `sent`; for a line without it, from the plan item its key -- or its
        split parent's, up the ladder -- spells; None when neither exists."""
        items = {item.key: item for item in self._plan_items}
        out = []
        for line in phase.slices.values():
            if (line.get("type") != report_type
                    or line.get("status") != "done"):
                continue
            if superseded_sub_slice(line):
                # A period child of a repaired POSITION is not its
                # parent's answer (the parent is asked again whole), so what
                # it carried cannot contradict a lesson -- the same skip
                # `report_aggregates` makes for `recorded`/`statuses`/`rows`.
                continue
            if isinstance(line.get("sent"), list):
                out.append(dict(item.split("=", 1) for item in line["sent"]))
                continue
            key, seen = line.get("key"), set()
            while key not in items and key in phase.slices and key not in seen:
                seen.add(key)
                key = phase.slices[key].get("split_of")
            out.append(sent_children(items[key]) if key in items else None)
        return out

    def _learn(self, phase, planned, exc, source):
        """Learn what `exc` teaches about `planned` and say so: the lessons
        taken, as `child=value` (empty when none). The lesson is on disk
        before the caller records the refused line (`Store.append_learned`),
        and the line carries what it taught."""
        pairs = self._learnable(phase, planned, exc)
        if not pairs:
            return []
        added = phase.learned.learn([{
            "type": planned.report_type, "child": child, "value": value,
            "code": exc.status_code, "source": source, "key": planned.key,
            "from": planned.from_date, "to": planned.to_date,
            "fiscal_year": planned.fiscal_year,
        } for child, value in pairs])
        if not added:
            return []
        self._pending_lessons.add(planned.report_type)
        for entry in added:
            self.printer.learned(entry["type"], entry["child"],
                                 entry["value"], entry["code"])
        return ["%s=%s" % (entry["child"], entry["value"]) for entry in added]

    def _learned_reask(self, phase, planned, recorded):
        """True when a RECORDED refusal is to be asked again because a lesson
        changed the request it describes.

        The line TAUGHT a lesson (`learned` on the line), the lesson is in
        this root's plan, and the request this invocation would send carries
        none of what it taught -- so it was refused for something we no
        longer send. This is what keeps the re-ask on a resume (the lesson is
        read back first, the refused line is still there), and what re-asks
        a slice whose key did not change because the learned child was not
        part of it. Bounded: the re-ask's own line taught nothing unless it
        taught a NEW lesson (a child fewer, and children are finite), and a
        line that taught nothing is never re-asked."""
        if recorded.get("status") != _REFUSED_STATUS:
            return False
        lessons = line_lessons(recorded)
        if not lessons or not phase.learned.resolves(recorded):
            return False
        sent = sent_children(planned)
        return not any(sent.get(child) == value for child, value in lessons)

    def _died_reask(self, phase, planned, recorded):
        """True when a slice whose session died and that could not be split
        is to be asked again -- ONCE, and only by a LATER invocation.

        A transport failure with no crash-dialog evidence counts as "died
        during this request", and an unsplittable slice (an as-of, a budget,
        an undated type, a day, the depth limit) becomes an `error` after
        that one failure. Without a door the root would stay exit 1 for that
        slice for good: a resume skips
        `error` lines and `--retry-refused` re-asks only `refused` ones. So a
        `--resume` (or `--reports-only`) asks it again once: by then a human
        has reopened QuickBooks, and if this request is what crashed it the
        price is one more crash -- bounded, because the re-ask's line carries
        `retried` and is never re-asked again. Never inside the invocation it
        died in (`phase.previous`), which is where an identical request
        would land on a QuickBooks that was just brought down by it."""
        if (recorded.get("status") != report_status("error")
                or recorded.get("split_reason") not in (SPLIT_SESSION_DIED,
                                                        SPLIT_IN_FLIGHT)
                or recorded.get("retried")):
            return False
        return phase.previous.get(planned.key) is recorded

    def _run_planned(self, phase, planned, depth=0, parent=None, grain=None,
                     root=None):
        """One planned report, with its sub-slicing underneath it.

        A slice the sidecar already describes is not read again: the sidecar
        is the authority on what is done, and it is written only after the
        response's raw page and JSON are on disk. "Describes" is the whole
        test and not only "carries the key" -- see `ReportPhase.recorded`
        and the split parent below.

        `root` is the PLANNED slice's key, carried down the ladder so a
        sub-slice key never nests two labels (`report_requests.sub_slice_key`).
        """
        recorded = phase.recorded(planned)
        retry_of = None
        died_reask = False
        if recorded is not None and _position_split(recorded):
            # The repair door: a POSITION recorded `split` by a version of
            # this tool that divided it by period (A/P aging as of a
            # fiscal-year end, in one-month children). Its children are
            # not its figure (`superseded_sub_slice`), so the parent itself
            # is asked again -- once: the line written below carries
            # `retried` before the request goes out, exactly like the died
            # re-ask, and nothing re-asks a line that carries it.
            phase.position_reasked += 1
            died_reask = True
            retry_of = recorded
        elif recorded is not None and recorded.get("status") != _SPLIT_STATUS:
            # Two doors out of "the sidecar says this is done", both read off
            # the RECORDED line. The first: a lesson changed the request the
            # line describes (`_learned_reask`). `--retry-refused`'s: the plan
            # can CHANGE between two invocations on one root (a regenerated
            # table), and where the dropped child is not part of the key the
            # new, different request would be stored under the same key -- so
            # `recorded` would skip it for ever and the refused slices would
            # stay lost.
            if self._learned_reask(phase, planned, recorded):
                phase.learned_reasked += 1
            elif self._died_reask(phase, planned, recorded):
                phase.died_reasked += 1
                died_reask = True
            elif self.retry_refused(recorded):
                phase.retried += 1
            else:
                return
            retry_of = recorded
        root = root or planned.key
        if recorded is not None and retry_of is None and self._resume_split(
                phase, planned, recorded, depth, root):
            return
        interrupted = recorded is None and phase.take_in_flight(planned)
        started = time.monotonic()
        line = self._slice_line(planned, depth, parent, grain, retry_of)
        if died_reask:
            # The "once" of the died-slice door is a property
            # of the RECORDED line on every path, so it is written BEFORE the
            # request goes out -- an `error` carrying `retried` and the
            # original reason. Whatever ends the re-ask (an answer, a refused
            # reopen, a kill on the blocked call, the cap) either replaces it
            # with a newer line or leaves it standing, and a standing one is
            # never re-asked: the door cannot reopen because the session did
            # not survive.
            phase.record(dict(
                line, status=report_status("error"),
                message=("asked again once after its session died (or, for "
                         "a point-in-time slice, after an earlier version "
                         "split it by period); this line is written before "
                         "the request goes out, so it is never asked a "
                         "third time"),
                split_reason=split_reason_of(recorded.get("split_reason"))))
        try:
            if interrupted:
                # A previous invocation ended while this request was out --
                # the shape of a crash, because the blocked call
                # only ends with a kill. Not sent again as it was.
                raise InterruptedInFlight()
            # What the watch thread writes to `IN_FLIGHT_NAME` if it sees
            # QuickBooks' crash dialog while this request is out.
            self._sending = in_flight_of(planned)
            try:
                result = self._read_planned(phase, planned)
            finally:
                self._sending = None
        except SessionEnded as exc:
            if getattr(exc, "died_during", False):
                # This request died with the session and the session could
                # not be reopened (or came back on another file). The run
                # stops, but the slice is recorded as a split parent now, so
                # `--resume` re-plans its ladder (`_resume_split`) and never
                # sends the request that took QuickBooks down again.
                children = report_requests.sub_slice_reports(
                    planned, depth, root_key=root)
                if children:
                    self.store.clear_report(phase.storage_name(planned))
                    phase.record(dict(
                        line, status=report_status("split"),
                        message=_message(exc),
                        seconds=round(time.monotonic() - started, 3),
                        split_reason=SPLIT_SESSION_DIED,
                        split_grain=children[0][1],
                        split_into=len(children)))
                elif not died_reask:
                    # Nothing smaller to ask: an `error` with the reason, so
                    # a later invocation asks it once (`_died_reask`) instead
                    # of resending it as an unrecorded slice every time.
                    # (A died re-ask already left its `retried` line above.)
                    phase.record(dict(
                        line, status=report_status("error"),
                        message=_message(exc),
                        seconds=round(time.monotonic() - started, 3),
                        split_reason=SPLIT_SESSION_DIED))
            raise
        except (QBStatus, QBError, report_requests.PlanError) as exc:
            code = exc.status_code if isinstance(exc, QBStatus) else None
            reason = split_reason(exc)
            children = (report_requests.sub_slice_reports(planned, depth,
                                                          root_key=root)
                        if reason else ())
            seconds = round(time.monotonic() - started, 3)
            if children:
                # The partial slice goes first, then the sub-slices.
                self.store.clear_report(phase.storage_name(planned))
                grain_name = children[0][1]
                phase.record(dict(
                    line, status=report_status("split"), statusCode=code,
                    message=_message(exc), seconds=seconds,
                    split_reason=reason, split_grain=grain_name,
                    split_into=len(children)))
                phase.sub_slices += len(children)
                self.printer.slice(planned.report_type,
                                   "split_%s" % planned.label, len(children),
                                   seconds, unit="rows")
                self._manifest_point(phase)
                self._run_children(phase, children, depth, planned.key,
                                   grain_name, root)
                return
            status = "refused" if isinstance(exc, QBStatus) else "error"
            message = (exc.status_message if isinstance(exc, QBStatus)
                       else _message(exc))
            if reason in (SPLIT_SESSION_DIED, SPLIT_IN_FLIGHT):
                # Nothing smaller to ask (a day, a fiscal-year budget, an
                # undated type, the ladder's depth): it stays an error, and
                # it is still not asked identically.
                message = ("the session died while this request was out (or "
                           "a previous run ended with it in flight) and it "
                           "cannot be split, so it is not asked again "
                           "identically")
            broken = isinstance(exc, ColumnMapBroken)
            if broken:
                # The slice's own counts on its line; the error entry
                # below carries the reason key once per type.
                message = exc.detail
            taught = []
            if status == "refused":
                # The lesson is on disk BEFORE the refused line.
                taught = self._learn(phase, planned, exc, "slice")
            phase.record(dict(
                line, status=report_status(status), statusCode=code,
                message=message, learned=taught,
                # QuickBooks names the offending element in a 3151/3152, and
                # that name is the whole diagnosis: without it a refusal can
                # only be attributed by comparing shapes.
                refused_elements=sorted(set(
                    (exc.named_elements + exc.named_values)
                    if isinstance(exc, QBStatus) else ())),
                # A broken column map's raw page is the evidence; its JSON
                # was never written.
                raw=exc.raw if broken else [],
                seconds=seconds, split_reason=reason))
            if status == "error":
                self.record_report_error(planned.report_type, exc, code)
            self.printer.slice(planned.report_type,
                               "%s_%s" % (status, planned.label), 0, seconds,
                               unit="rows")
            self._manifest_point(phase)
            return
        result.pop("payload", None)
        line.update({key: value for key, value in result.items()
                     if key in _SIDECAR_ENTRY})
        line["status"] = report_status("done")
        line["seconds"] = round(time.monotonic() - started, 3)
        phase.record(line)
        self.printer.slice(planned.report_type, "done_%s" % planned.label,
                           line["rows"] or 0, line["seconds"], unit="rows")
        self._manifest_point(phase)

    def _manifest_point(self, phase):
        """Rewrite the manifest every REPORT_MANIFEST_EVERY slices.

        The aggregates are RECOMPUTED from the sidecar here, never
        accumulated beside it, which is what makes the lag harmless: a
        manifest that is up to N slices behind describes exactly the sidecar
        it was derived from, and the next write catches up by reading the
        evidence again.

        Recomputing is a pass over every line the sidecar holds, so it
        happens only when the manifest is actually written -- per slice it
        would be a second quadratic cost next to the one the sidecar exists
        to remove.
        """
        if phase.since_manifest < REPORT_MANIFEST_EVERY:
            return
        phase.since_manifest = 0
        self._refresh_report_manifest(phase)
        if phase.progress is not None:
            phase.progress()

    def _refresh_report_manifest(self, phase):
        aggregates = phase.aggregates()
        self.report_types = aggregates
        self.report_run = phase.section(aggregates)
        return aggregates

    def _verify_fiscal_year(self, phase, grid):
        """Fiscal-year verification: QuickBooks' own words about one year.

        The candidates are budget requests (the only group that takes a
        `FiscalYear` instead of a date range, so the subtitle is QuickBooks'
        statement of what that fiscal year MEANS) and they are tried in order
        until one answers with a subtitle that can be read: a company file may
        hold no budget for a given year, and a response with no subtitle
        verifies nothing. A refusal or an unreadable subtitle moves on to the
        next candidate; a subtitle that CONTRADICTS the plan is the answer and
        stops the search.

        The accepted difference is the fiscal year in progress, which
        QuickBooks truncates at the run date (only the year containing the
        run date comes back short). An off-by-one-year grid still fails, which
        is the only thing this check was ever for.
        """
        verdict, used = None, None
        # Candidates whose request died with the session
        # (or was in flight at a crash in an earlier invocation). Each is held
        # back until the search ends: once a later candidate verified the
        # fiscal year, a crashed one is a request nobody needs any more and
        # is recorded `skipped` with no error entry, so it cannot keep the
        # run at exit 1; without a verdict it is recorded as the `error` it is.
        crashed = []
        for planned, period in report_requests.fiscal_year_verification(grid):
            line = self._slice_line(planned, 0, None, None)
            started = time.monotonic()
            if phase.take_in_flight(planned):
                # Never sent again as it was: it may be what crashed
                # QuickBooks in the invocation that was killed.
                crashed.append((line, InterruptedInFlight(), 0.0))
                continue
            self._sending = in_flight_of(planned)
            try:
                result = self._read_planned(phase, planned)
            except SessionEnded:
                raise
            except SessionDied as exc:
                crashed.append((line, exc,
                                round(time.monotonic() - started, 3)))
                continue
            except (QBStatus, QBError, report_requests.PlanError) as exc:
                code = exc.status_code if isinstance(exc, QBStatus) else None
                status = "refused" if isinstance(exc, QBStatus) else "error"
                phase.record(dict(
                    line, status=report_status(status), statusCode=code,
                    message=(exc.status_message if isinstance(exc, QBStatus)
                             else _message(exc)),
                    seconds=round(time.monotonic() - started, 3)))
                if status == "error":
                    self.record_report_error(planned.report_type, exc, code)
                continue
            finally:
                self._sending = None
            payload = result.pop("payload", None)
            candidate = report_requests.verify_fiscal_year(payload, period)
            line.update({key: value for key, value in result.items()
                         if key in _SIDECAR_ENTRY})
            line["status"] = report_status("done")
            line["seconds"] = round(time.monotonic() - started, 3)
            phase.record(line)
            verdict, used = candidate, planned.key
            if candidate.ok or candidate.reason not in (
                    "fy_subtitle_absent", "fy_subtitle_unparsed"):
                break
        verified = verdict is not None and verdict.ok
        for line, exc, seconds in crashed:
            if verified:
                phase.record(dict(
                    line, status=report_status("skipped"), seconds=seconds,
                    message=("the session died while this verification "
                             "candidate was out (or a previous run ended "
                             "with it in flight); a later candidate verified "
                             "the fiscal year, so it is not needed")))
                continue
            phase.record(dict(line, status=report_status("error"),
                              message=_message(exc), seconds=seconds))
            self.record_report_error(line["type"], exc)
        phase.fiscal_year = {
            "ok": bool(verdict is not None and verdict.ok),
            "reason": (verdict.reason if verdict is not None
                       else "fy_subtitle_absent"),
            "key": used, "requests": phase.sent,
            "planned": list(verdict.planned) if verdict is not None else [],
            "reported": [value for value in (verdict.reported
                                             if verdict is not None
                                             else ())],
        }
        return verdict

    def absent_column_capabilities(self):
        """The documented column capabilities this run MEASURED as absent.

        **Derived, not probed, and not predicted.** Intuit documents one
        status code per capability (`reports.COLUMN_CAPABILITIES`: 3262 the
        payroll subscription, ProGuide page 114; 3261 the personal-data
        permission, page 113), and each code's message is a fixed product
        string about the COMPANY FILE and the application's access to it --
        not about the request that happened to receive it. So any request of
        this run that was answered with one of those codes is a measurement
        of that capability's absence, and this run has already made it by
        the time the report phase starts:

          * `run()` reads every record type first, and on a file without the
            payroll subscription `PayrollItemNonWage` answers 3262
            (`KNOWN_GAPS`) -- an error entry with its status code;
          * the ten basic reports go out before the plan, and both payroll
            reports answer 3262 on such a file;
          * `--reports-only` carries the root's own error entries
            (`run_reports_only` loads them from the manifest), so the
            derivation holds there too.

        That is why the probe needs no extra request for it. What this cannot
        do is prove a capability PRESENT: a root whose record phase never
        met a 3262 says nothing, which is exactly why
        `report_requests.accepted_columns` keeps its own fallback for a
        refusal that names nothing.
        """
        codes = set()
        for error in self.errors:
            if isinstance(error, dict):
                codes.add(error.get("statusCode"))
        for entry in (self.reports or {}).values():
            if isinstance(entry, dict):
                codes.add(entry.get("statusCode"))
        absent = set()
        for code in codes:
            if not isinstance(code, int) or isinstance(code, bool):
                continue
            capability = reports.capability_of_code(code)
            if capability:
                absent.add(capability)
        return tuple(sorted(absent))

    def _probe_columns(self, phase, grid):
        """R5: the accepted `IncludeColumn` set per report type, MEASURED.

        One request per type over a one-day period carrying every candidate
        **this company file can be asked for**, and on a refusal the column
        QuickBooks itself names is dropped and the request asked again
        (`report_requests.accepted_columns`). The probe's responses are NOT
        stored: the probe asks a yes/no about the request shape, the one-day
        period it uses is read again by that type's own slices, and a stored
        response per type would be one more thing to explain. What IS stored is
        every refusal's status code, every element name it quoted and its
        redacted message (`refused_codes`, `refused_columns`,
        `refused_elements`, `refused_messages`), plus the columns that were
        never asked for and why (`excluded_columns`, `excluded_reason`).

        **The candidate set is limited to what this company file can be asked
        for.** Some candidates are payroll columns Intuit documents as
        restricted, and ProGuide page 114 says a restricted `IncludeColumn`
        the application cannot access fails *the entire request*. On a file
        with no payroll subscription every probed type would answer 3262
        naming nothing, so the probe would have nothing to drop, every type
        would end with an empty accepted set, and every slice would go out
        with QuickBooks' default layout instead of the measured columns (no
        `TxnID` among them).
        `absent_column_capabilities()` derives the missing capability from
        what this run has ALREADY measured, so no probe request is spent
        learning it again; the probe's own fallback covers the case where
        nothing was measured before it.

        A probe request that dies with the session is asked again over the
        next probe period, never identically (`ProbeCrashed` when none is
        left). A probe that fails for a reason that is not a refusal (that,
        a parse error) is one recorded error entry for that type, `failed`
        (unmeasured, so the run exits 1), and the type goes out in
        QuickBooks' DEFAULT layout -- no `IncludeColumn` -- so its slices
        still go out and QuickBooks' answer per slice is recorded. Not the
        full candidate set, which QuickBooks mis-describes, and not dropping
        the type, which would turn a transport failure into a silent gap.

        **A measurement is made once per root.** Every finished result
        is appended to `PROBE_RECORD_NAME` before the type's first slice, and
        a later invocation (`--resume`, `--reports-only`) takes each type's
        set from there -- or, on a root written before that record existed,
        from its last manifest (`_manifest_probes`) -- and sends no probe for
        it, as long as it was measured under this invocation's
        `probe_conditions` (same company file, same candidate list, same
        capability exclusions). A type with another record is probed again, and
        when that probe fails the recorded set stands (`reprobe_failed`): a
        later failure never downgrades an earlier success. Only a type the root
        holds no finished set for falls back to the default layout above.
        """
        span = spike_record_span(self.spike_result)
        # MONTHS of this run's own records, never one day. Per type, the
        # quietest months of its kind first (the convergence) and
        # its busiest once (the confirmation): `AuditTrail` filters on when
        # a transaction was changed, every other type on its date.
        by_date, by_change = record_months(self.store)
        record_end = span[1] if span else None
        phase.probe_periods = report_requests.probe_periods(
            grid, by_date, record_end)
        wanted = frozenset(report_requests.column_probe_types())
        absent = self.absent_column_capabilities()
        excluded = reports.restricted_columns(absent)
        excluded_reason = None
        if excluded:
            excluded_reason = report_requests.excluded_reason_line(absent,
                                                                  excluded)
            self.printer.columns_excluded(
                excluded, len(report_requests.column_candidates()),
                reports.absent_capabilities_of(excluded, absent))
        # The EFFECTIVE plan: `probe_report` builds the type's own request
        # shape, so a child QuickBooks measured as refused for that type
        # would otherwise make the probe measure an impossible request. That
        # is not hypothetical: the Journal's probe would spend its whole
        # budget and come back with an EMPTY accepted column set while
        # `GeneralLedger` (the same request, one child fewer) converges.
        # A converged set the root already holds is reused, not measured
        # again: re-probing every type on a repair risks a probe crashing
        # QuickBooks and the stored responses being replaced by the default
        # layout.
        conditions = probe_conditions(excluded, self.holder.accepted_path)
        held = self._recorded_probes(wanted, conditions, phase)
        allowed = (set(report_requests.column_candidates())
                   - set(excluded))
        for entry in phase.learned.plan_entries():
            if entry.report_type not in wanted:
                continue
            recorded = held.get(entry.report_type)
            # What the recorded set stands as NOW, without the columns
            # QuickBooks was measured to refuse for this type.
            standing = (standing_set(recorded[0], entry.report_type)
                        if recorded is not None else None)
            refusals = reports.measured_column_refusals(entry.report_type)
            if refusals:
                self.printer.columns_refused(entry.report_type, refusals)
            if recorded is not None and recorded[2]:
                self._reuse_probe(phase, entry.report_type, standing,
                                  recorded[1], type_probe_conditions(
                                      conditions, entry.report_type))
                continue
            # The probe request is built from the type's CURRENT entry, and
            # a lesson the probe itself teaches replaces it: QuickBooks
            # naming a non-column child of the probe's request -- the
            # `Journal`'s `ReportPostingStatusFilter` was exactly that -- is
            # learned like a slice's refusal, the request is asked again
            # without it, and the column search goes on. Without this the
            # type would end `bounded` with NO column at all, i.e. every slice
            # of it would read QuickBooks' default layout.
            current = [entry]
            kind = (by_change if reports.EVENT_MONTHLY in entry.periods
                    else by_date)
            converging = report_requests.probe_periods(grid, kind,
                                                       record_end)
            busiest = report_requests.probe_confirmation_period(kind)
            periods = list(converging)
            if busiest is not None and busiest not in periods:
                periods.append(busiest)
            confirm_at = (periods.index(busiest) if busiest is not None
                          else None)
            # Which of `periods` the next request asks over. An undated type
            # is asked with no period at all, so another period would be the
            # same request again (`probe_report`).
            at = [0]
            undated = reports.UNDATED in entry.periods
            # True once the probe asks its confirmation.
            confirming = [False]

            def next_period(at=at, undated=undated, count=len(converging)):
                if undated or at[0] + 1 >= count:
                    return False
                at[0] += 1
                return True

            def confirm(at=at, undated=undated, index=confirm_at,
                        confirming=confirming):
                """Move to the busiest month for the one confirmation;
                False when there is none, or it is the month just asked."""
                if undated or index is None or at[0] == index:
                    return False
                at[0] = index
                confirming[0] = True
                return True

            def send(columns, current=current, at=at, periods=periods,
                     confirming=confirming):
                """None when accepted; a `ProbeRefusal` when not.

                The names come off `QBStatus`, which parses them out of the
                refusal under two gates (the `element` / `enumerated value`
                phrase and `reports.SCHEMA_VOCABULARY`), so what reaches the
                search is schema vocabulary and never record content. The
                message is `QBStatus.status_message`, i.e. already through
                `qbxml._message`: quoted spans out, whitespace collapsed,
                cut to `MAX_MESSAGE_LEN`. It is carried because a code
                without words is hard to diagnose later: the sentence that
                says what a code MEANS is otherwise unrecoverable from the
                root.

                An accepted request answers a `ProbeAnswer`: its row
                count and whether its column map held, which is what the
                search converges on. A broken map is an answer here, not an
                error: it is the measurement the probe exists to make.
                """
                while True:
                    planned = report_requests.probe_report(
                        current[0], columns, periods[at[0]])
                    # A probe request a previous
                    # invocation had in flight at a crash (`IN_FLIGHT_NAME`)
                    # is never sent again as it was, and one that died with
                    # the session in this invocation (`SessionDied`, raised
                    # after the reopen) is not either: both are asked over
                    # the NEXT probe period, like a slice is asked smaller.
                    # With no period left the probe has failed
                    # (`ProbeCrashed`) and the type falls back to QuickBooks'
                    # default layout below. A CONFIRMATION that dies is not a
                    # failed probe: the set already converged over the quiet
                    # months and is kept, unconfirmed (`ConfirmationDied`);
                    # it is never re-sent here either.
                    if phase.take_in_flight(planned):
                        if confirming[0]:
                            raise report_requests.ConfirmationDied()
                        if next_period():
                            continue
                        raise ProbeCrashed(InterruptedInFlight())
                    # What the watch thread writes to `IN_FLIGHT_NAME` if it
                    # sees QuickBooks' crash dialog while this request is out.
                    self._sending = in_flight_of(planned)
                    try:
                        answered = self._read_planned(phase, planned,
                                                      store=False)
                    except SessionDied as exc:
                        if confirming[0]:
                            raise report_requests.ConfirmationDied()
                        if next_period():
                            continue
                        raise ProbeCrashed(exc) from None
                    except ColumnMapBroken as exc:
                        return probe_answer(exc.check)
                    except QBStatus as exc:
                        if self._learn(phase, planned, exc, "probe"):
                            current[0] = phase.learned.entry(
                                planned.report_type)
                            continue
                        return report_requests.ProbeRefusal(
                            exc.status_code, exc.named_elements,
                            exc.named_values, exc.status_message)
                    finally:
                        self._sending = None
                    return probe_answer(answered["column_map"])

            started = time.monotonic()
            # What this probe really sent, for a
            # re-probe that fails while the recorded set stands.
            sent_before = phase.sent
            try:
                # The proof columns come first only
                # for the types a proof reads by column.
                measured = report_requests.accepted_columns(
                    send, absent=absent, next_period=next_period,
                    confirm=confirm,
                    required=probe_required_columns(entry.report_type),
                    refused=refusals)
            except SessionEnded:
                raise
            except (QBError, report_requests.PlanError) as exc:
                if (recorded is not None
                        and set(standing["accepted_columns"]) <= allowed):
                    # A re-probe (the conditions changed) that fails does not
                    # undo the finished set the root holds -- that set stands,
                    # the type is neither `failed` nor unmeasured, and the
                    # failure is said on the type's line and in
                    # `report_plan.probe.reprobe_failed`.
                    self._reuse_probe(phase, entry.report_type, standing,
                                      recorded[1], type_probe_conditions(
                                          conditions, entry.report_type),
                                      reprobe_failed="failed",
                                      requests=phase.sent - sent_before,
                                      seconds=time.monotonic() - started)
                    continue
                self.record_report_error(entry.report_type, exc)
                phase.fallback_types.add(entry.report_type)
                # QuickBooks' DEFAULT layout: no `IncludeColumn` at all. The
                # full candidate set is not used: QuickBooks mis-describes
                # its columns for large sets, so ONE crash in the probe would
                # make every slice of the type `column_map_broken`. The
                # default layout is the one that maps cleanly.
                # The type stays `failed` -- unmeasured and loud
                # (`columns_unmeasured`) -- and a later invocation whose probe
                # measures a set re-asks these slices with it
                # (`ReportPhase.recorded`: a line carrying another column
                # count is not the request that invocation would send).
                # This is reached only when the root holds no finished
                # set for the type (else it stood, above); a slice an earlier
                # invocation answered with a measured set is kept, not asked
                # again in this layout (`ReportPhase.fallback_types`).
                kept = []
                phase.probe[entry.report_type] = {
                    "accepted_columns": kept,
                    "columns": len(kept),
                    "bounded": None, "independent": None,
                    "requests": None, "failed": True,
                    "refused_codes": [], "refused_columns": [],
                    "refused_elements": [], "refused_messages": [],
                    "excluded_columns": list(excluded),
                    "excluded_reason": excluded_reason,
                    "feature_gap": None,
                    "integrity": None, "value_checked": None,
                    "broken_columns": [],
                    "probe_period": list(periods[at[0]]),
                    "confirmation_period": list(busiest or ()),
                    "confirmed": None,
                    "required_broken": [], "trace": [],
                    "not_offered": [], "empties_report": [],
                }
                self.printer.slice(entry.report_type, "probe_failed", 0,
                                   time.monotonic() - started, unit="rows")
                continue
            phase.probe[entry.report_type] = {
                "accepted_columns": list(measured.accepted),
                "columns": len(measured.accepted),
                "bounded": measured.bounded,
                "independent": measured.independent,
                "requests": measured.requests, "failed": False,
                # QuickBooks' own words, kept: which codes it refused with,
                # which candidate columns it named invalid, and which element
                # it named that is NOT a column -- the last one is the
                # per-type child-validity oracle at the cost of one request
                # (e.g. `Journal`'s `ReportPostingStatusFilter`).
                "refused_codes": list(measured.codes),
                "refused_columns": list(measured.dropped),
                "refused_elements": list(measured.elements),
                # QuickBooks' own words per refusal, redacted. A code with no
                # message is hard to diagnose: 3262 names no element, so
                # `refused_elements` stays empty and nothing else says what
                # the code was about.
                "refused_messages": list(measured.messages),
                # Which documented-restricted columns this type was never
                # asked for, and why (ProGuide pages 113-114). An accepted
                # set that is short of a column is never silent about it.
                "excluded_columns": list(measured.excluded),
                "excluded_reason": measured.excluded_reason,
                # QuickBooks refused the type WHOLE for the company
                # file's own state (3262 with no payroll subscription), so
                # there was no column set to measure -- a finished fact.
                "feature_gap": measured.feature_gap,
                # Whether the accepted set's column map was seen to
                # hold (`integral` / `converged`), whether the value guard
                # had rows to check (`value_checked`; False = no probe
                # period had a row, provisional); the requested columns left
                # out because the map broke with them (`column_map_broken`,
                # by name -- a column QuickBooks declared no ColDesc for is
                # one of them, by the declared-set rule); and the period the
                # last request asked over.
                "integrity": measured.integrity,
                "value_checked": measured.value_checked,
                "broken_columns": list(measured.broken),
                "probe_period": list(periods[at[0]]),
                # The busiest month the converged set was asked over
                # once more, and whether it mapped there (False: converged
                # again over it; None: not asked).
                "confirmation_period": list(busiest or ()),
                "confirmed": measured.confirmed,
                # The proof columns that did not map even alone (loud),
                # and every request the probe sent, counts and names only.
                "required_broken": list(measured.required_broken),
                "trace": [dict(item) for item in measured.trace],
                # Left out because QuickBooks ignored them,
                # or because adding one emptied (or got refused) the answer.
                "not_offered": list(measured.not_offered),
                "empties_report": list(measured.empties_report),
            }
            outcome = probe_unfinished_reason(phase.probe[entry.report_type])
            if (outcome is None and recorded is not None
                    and not measured.accepted
                    and standing["accepted_columns"]):
                # The same class: an EMPTY set where the root holds a
                # measured one is no column at all (`columns_all_empty`'s
                # reading of an empty set, per type).
                outcome = "empty"
            kept = (outcome is not None and recorded is not None
                    and set(standing["accepted_columns"]) <= allowed)
            # On disk before the type's first slice goes out, so a
            # later invocation reuses it instead of measuring it again. A
            # re-probe whose result did not replace the recorded set is
            # written too, as evidence, marked `kept_recorded`; neither it
            # nor any unfinished line hides a finished line of the type
            # (`Store.load_probe_records`).
            record = {"type": entry.report_type, "source": "probe",
                      "recorded_at": _now(),
                      "conditions": type_probe_conditions(
                          conditions, entry.report_type),
                      "measured": phase.probe[entry.report_type]}
            if kept:
                record["kept_recorded"] = outcome
            self.store.append_probe_record(record)
            if kept:
                # A re-probe that FINISHES unfinished
                # (bounded, not independent, converged empty, a proof column
                # broken, or empty where a set was measured) is a failure of
                # the same kind as one that raises: the finished set the root
                # holds stands, and the outcome is named
                # (`columns_reprobe_failed`).
                self._reuse_probe(phase, entry.report_type, standing,
                                  recorded[1], type_probe_conditions(
                                      conditions, entry.report_type),
                                  reprobe_failed=outcome,
                                  requests=measured.requests,
                                  seconds=time.monotonic() - started)
                continue
            # A measurement that did not finish says so on its own
            # line, with the type's name, and again at the end of the run
            # (`Printer.columns_unmeasured`) and in the exit code.
            parts = ["probe"]
            if measured.bounded:
                parts.append("bounded")
            if measured.independent is False:
                parts.append("not_independent")
            if measured.feature_gap is not None:
                parts.append("feature_gap")
            if measured.integrity == "converged":
                parts.append(measured.integrity)
                if not measured.accepted:
                    parts.append("empty")      # unmeasured, loud
            if measured.integrity == report_requests.NO_BLANK:
                # Measured on every answer; this type's slices are
                # checked without `Blank`, and the line says so.
                self._no_blank_types.add(entry.report_type)
                parts.append(measured.integrity)
            if measured.value_checked is False:
                parts.append("no_rows")
            if measured.confirmed is False:
                parts.append("reconverged")
            if measured.confirmed == report_requests.CONFIRMATION_DIED:
                parts.append("unconfirmed")
            if measured.required_broken:
                parts.append("required_broken")
            self.printer.slice(entry.report_type, "_".join(parts),
                               measured.requests,
                               time.monotonic() - started, unit="rows")
        self._manifest_point(phase)

    def _recorded_probes(self, wanted, conditions, phase):
        """{report type: (measured, source, reusable)} for every type of
        `wanted` whose FINISHED column set the root already holds.

        `PROBE_RECORD_NAME` first (its latest line per type; a type whose
        latest line is not finished is probed again); for a type with no
        line there, a root written before that record existed is read
        through its last manifest (`_manifest_probes`). `reusable` is True when
        the set was measured under this invocation's `probe_conditions`; a
        finished set measured under other conditions is probed again, and it
        stands if that probe fails."""
        out = {}
        records = self.store.load_probe_records()
        for name, record in records.items():
            if (name in wanted and probe_finished(record["measured"])
                    and not record.get("kept_recorded")):
                out[name] = (dict(record["measured"]), "record",
                             record["conditions"] == type_probe_conditions(
                                 conditions, name))
        for name, item in self._manifest_probes(wanted, conditions,
                                                phase).items():
            if name not in out:
                # A type with no FINISHED record line (none, or only an
                # unfinished re-probe's evidence) is read from the manifest.
                out[name] = item
        # A set no probe request ever checked against a row
        # (`value_checked` False) is not reused for a type whose requests
        # now return rows -- it was measured on empty answers, where
        # QuickBooks answers a refused column 0 (the AuditTrail's TxnID and
        # OriginalAmount). It stays the fallback if the new probe fails.
        with_rows = types_with_data_rows(phase.slices)
        return {name: ((measured, source, False)
                       if (reusable and name in with_rows
                           and measured.get("value_checked") is False)
                       else (measured, source, reusable))
                for name, (measured, source, reusable) in out.items()}

    def _manifest_probes(self, wanted, conditions, phase):
        """The finished column sets a root's LAST manifest holds when it
        predates the probe record, as
        `_recorded_probes` items. The names are there and nowhere else: the
        sidecar keeps each slice's column COUNT (`columns`) and its
        non-column children (`sent`), never the `IncludeColumn` names.

        A type counts only when that manifest measured it to the end (in
        none of `UNMEASURED_COLUMN_KEYS`), every accepted name is one of this
        code's candidates, the manifest probed the same number of candidates,
        and every slice of the type the sidecar holds with a measured set
        carries that set's count -- a manifest set the stored slices
        contradict describes no slice and is measured again. Reusable when
        the company file and the type's exclusions also agree; the candidate
        list itself is compared by count and membership, the only form the
        manifest keeps."""
        probe = self._prior_probe
        types = self._prior_report_types
        candidates = report_requests.column_candidates()
        if (not isinstance(types, dict) or not isinstance(probe, dict)
                or probe.get("candidates") != len(candidates)):
            return {}
        unmeasured = set()
        for key in UNMEASURED_COLUMN_KEYS:
            values = probe.get(key)
            if isinstance(values, list):
                unmeasured.update(value for value in values
                                  if isinstance(value, str))
        company = self._prior_company_path
        company = (probe_digest([company_file_key(company)])
                   if isinstance(company, str) and company.strip() else None)
        out = {}
        for name in wanted:
            item = types.get(name)
            if (name in unmeasured or not isinstance(item, dict)
                    or "probe_requests" not in item
                    or not isinstance(item.get("accepted_columns"), list)):
                continue
            measured = {}
            for field, stored in _MANIFEST_PROBE_FIELDS:
                value = item.get(stored)
                if (isinstance(_PROBE_MEASURED[field], tuple)
                        and value is None):
                    value = []
                measured[field] = value
            measured["columns"] = len(measured["accepted_columns"])
            measured["failed"] = False
            try:
                spike._check(measured, _PROBE_MEASURED, "manifest_probe")
            except SchemaError:
                continue
            accepted = measured["accepted_columns"]
            if (not all(isinstance(column, str) and column in candidates
                        for column in accepted)
                    or len(set(accepted)) != len(accepted)
                    or not probe_finished(measured)):
                continue
            counts = {line.get("columns") for line in phase.slices.values()
                      if line.get("type") == name
                      and line.get("status") != _SPLIT_STATUS
                      and isinstance(line.get("columns"), int)
                      and not isinstance(line.get("columns"), bool)
                      and line["columns"] > 0}
            if counts - {len(accepted)}:
                continue
            # The manifest keeps no date axis, so a set it holds for an
            # event-dated type was measured on an axis nobody recorded:
            # never reusable, only a fallback.
            reusable = (company is not None
                        and company == conditions["company"]
                        and sorted(measured["excluded_columns"])
                        == conditions["excluded"]
                        and reports.date_axis(name) is None
                        and not reports.measured_column_refusals(name))
            out[name] = (measured, "manifest", reusable)
        return out

    def _reuse_probe(self, phase, name, measured, source, conditions,
                     reprobe_failed=None, requests=0, seconds=0.0):
        """Make a recorded finished set this invocation's result for `name`:
        `columns_reused` naming where it came from, and -- for a set read
        back from a manifest that predates the record -- a
        `PROBE_RECORD_NAME` line, so
        the next invocation finds it even after this one rewrites the
        manifest. `requests` is what THIS invocation sent for the type: 0
        when the set is reused, the re-probe's own count when a re-probe
        failed (`reprobe_failed`: `failed`, or the unfinished reason of
        `probe_unfinished_reason`) and the recorded set stood."""
        if source == "manifest" and not reprobe_failed:
            # Only a set measured under THIS invocation's conditions is
            # written with them; a kept one keeps no new line.
            self.store.append_probe_record({
                "type": name, "source": "manifest", "recorded_at": _now(),
                "conditions": conditions, "measured": dict(measured)})
        result = dict(measured, requests=int(requests or 0), failed=False)
        result["reused"] = "manifest" if source == "manifest" else "record"
        result["reprobe_failed"] = reprobe_failed or None
        phase.probe[name] = result
        if result.get("integrity") == report_requests.NO_BLANK:
            self._no_blank_types.add(name)
        self.printer.slice(
            name, "probe_reused_kept" if reprobe_failed else "probe_reused",
            len(result["accepted_columns"]), seconds, unit="columns")

    def run_report_plan(self, progress=None):
        """The report plan: every report the schema defines, resumable.

        The order is the order the facts have to arrive in:

          1. The fiscal-year verification, because a wrong convention makes
             thousands of the requests ask about the wrong year and
             `report_requests.plan()` refuses to plan without a passing
             verdict;
          2. R5's column probe, because every slice of a type carries the
             columns it measured (one request per slice with all accepted
             columns, never one per column);
          3. the plan itself, slice by slice, each one recorded on its own
             line in the append-only sidecar before the next is asked for.

        Nothing here is fatal except a refused reopen: a refusal is recorded
        with its status code, an error is recorded and counted, and the cap
        (`--max-requests`) stops the phase with `request_cap_reached` in
        `unverified` and a non-zero exit.
        """
        if self.args.only:
            # The same rule as the ten basic reports: a targeted run reads part
            # of one type and the reports describe the whole company file.
            return self.report_types
        month, source = self.company_first_month()
        grid = self.report_calendar(month)
        if grid is None:
            # Nothing measured to lay a grid on: the plan is not sent and
            # the reports over the fiscal-year grid stay unasked-for. The
            # gate for that is `EMPTY_REPORT_PLAN_REASON` (`planned: 0`
            # below) and NOT `every_report_skipped`, which counts report
            # entries and is vacuously satisfied by a plan that has none.
            # A narrowed run is exempt from both, by the same table.
            self.report_run = {"planned": 0, "sent": 0, "stopped": "no_grid",
                               "max_requests": int(getattr(
                                   self.args, "max_requests",
                                   DEFAULT_MAX_REQUESTS))}
            return self.report_types
        phase = ReportPhase(self.store,
                            getattr(self.args, "max_requests",
                                    DEFAULT_MAX_REQUESTS),
                            grid=grid, first_month_source=source,
                            progress=progress)
        self.report_run = phase.section()
        self.printer.section("reports")
        try:
            return self._report_plan_phase(phase, grid)
        except SessionEnded:
            # The run ends here (`run()` / `run_reports_only()` record it),
            # but the manifest still describes every line the sidecar holds.
            phase.stopped = "session_ended"
            self._finish_report_plan(phase)
            raise

    def _build_plan(self, phase, grid, verdict, accepted, windowed):
        """The plan as this root now stands: the effective entries with every
        lesson learned so far, keyed by the plan before any lesson
        (`LearnedRefusals.varying`)."""
        return report_requests.plan(
            grid, verdict, accepted=accepted,
            entries=phase.learned.plan_entries(),
            varying=phase.learned.varying(),
            record_span=(None if windowed
                         else spike_record_span(self.spike_result)),
            # AuditTrail filters on when a transaction was entered or
            # changed, so it covers this root's own record change times and
            # runs through today; a year-windowed run asks the grid only.
            event_window=(None if windowed else report_requests.event_window(
                self._event_span())),
            # The Cash GeneralLedger's slices, sized by the root's own
            # records (quarters when it has none).
            month_rows=self._cash_forecast()[0])

    def _cash_forecast(self):
        """`cash_ledger_month_rows` of this root, computed once per
        invocation (the plan is rebuilt after every lesson)."""
        if not hasattr(self, "_cash_forecast_cache"):
            # A `--reports-only` root's record phase ran in another
            # invocation, so its `finished_at` must be set; inside `run()`
            # the partial manifest is this invocation's own.
            self._cash_forecast_cache = cash_ledger_month_rows(
                self.store, None,
                bool(getattr(self.args, "reports_only", None)))
        return self._cash_forecast_cache

    def _event_span(self):
        """The root's (earliest, latest) record change time, computed once
        per invocation (`record_event_span`): the plan is rebuilt after every
        lesson and must not re-read every NDJSON file each time."""
        if not hasattr(self, "_event_span_cache"):
            self._event_span_cache = record_event_span(self.store)
        return self._event_span_cache

    def _report_plan_phase(self, phase, grid):
        try:
            verdict = self._verify_fiscal_year(phase, grid)
            if verdict is None or not verdict.ok:
                if report_requests.UNVERIFIED_REASON not in self.unverified:
                    self.unverified.append(report_requests.UNVERIFIED_REASON)
                phase.stopped = report_requests.UNVERIFIED_REASON
                return self._finish_report_plan(phase)
            self._probe_columns(phase, grid)
            accepted = {name: measured["accepted_columns"]
                        for name, measured in phase.probe.items()}
            # The grid is checked against the measured record span -- a
            # record outside it is a record no slice ever asks for -- EXCEPT
            # when the operator narrowed the years on purpose: the records
            # outside that window were not read either, so the grid is not
            # expected to contain them, and such a run is a restriction and
            # no completeness claim (`restrictions_of`).
            windowed = (self.args.from_year is not None
                        or self.args.to_year is not None)
            # The probe's own lessons are already in the entries it planned
            # with; the plan below is built from them.
            self._pending_lessons.clear()
            try:
                planned = self._build_plan(phase, grid, verdict, accepted,
                                           windowed)
            except report_requests.PlanError as exc:
                # A grid that does not contain the measured record span, or a
                # registry entry this planner cannot fill: one error entry,
                # and no plan is sent on a plan that is wrong.
                self.record_error("report:plan", message=_message(exc))
                phase.stopped = "plan_error"
                return self._finish_report_plan(phase)
            items = self._adopt_plan(phase, planned)
            self._record_cash_slicing(phase, planned)
            index = 0
            while index < len(items):
                item = items[index]
                index += 1
                self._run_planned(phase, item)
                if not self._pending_lessons:
                    continue
                # QuickBooks named a child of ours for these types. The
                # plan is rebuilt with the lesson, and the types it touched
                # are walked again from their first slice: an answered slice
                # is skipped by the sidecar, the refused slice is asked again
                # without the child (`_learned_reask`, or a new key where the
                # child was part of the key), variants that became identical
                # are one request now, and every later slice is built
                # without it. Every other type keeps its place in the plan.
                learned_types = set(self._pending_lessons)
                self._pending_lessons.clear()
                rebuilt = self._adopt_plan(phase, self._build_plan(
                    phase, grid, verdict, accepted, windowed))
                items = (items[:index]
                         + [p for p in rebuilt
                            if p.report_type in learned_types]
                         + [p for p in items[index:]
                            if p.report_type not in learned_types])
        except ReportCapReached:
            phase.stopped = REQUEST_CAP_REASON
        return self._finish_report_plan(phase)

    def _record_cash_slicing(self, phase, planned):
        """Say how the Cash GeneralLedger is sliced, once, before its
        first request -- row-sized from the records, or quarters and why."""
        count = sum(1 for item in planned
                    if item.report_type == CASH_LEDGER_REPORT_TYPE)
        if not count:
            return
        month_rows, source = self._cash_forecast()
        phase.cash_ledger = {
            "slicing": (reports.ROW_SIZED if month_rows is not None
                        else "quarterly"),
            "source": source,
            "cap": report_requests.CASH_LEDGER_ROW_CAP,
            "factor": report_requests.CASH_FORECAST_FACTOR,
            "slices": count,
        }
        self.printer.cash_ledger(count, source,
                                 report_requests.CASH_LEDGER_ROW_CAP)

    def _adopt_plan(self, phase, planned):
        """Make `planned` the phase's plan (its counts and items)."""
        planned = list(planned)
        phase.planned = collections.Counter(
            item.report_type for item in planned)
        phase.planned_items = tuple(planned)
        phase.total = len(planned)
        self._plan_items = tuple(planned)
        return planned

    def _finish_report_plan(self, phase):
        """The phase's last write, whatever ended it: the aggregates are
        recomputed from the sidecar one more time, so the manifest a reader
        opens describes every line the run recorded."""
        self._refresh_report_manifest(phase)
        if phase.progress is not None:
            phase.progress()
        return self.report_types

    # -- the verdict ----------------------------------------------------
    def finish(self, manifest):
        """Classify the errors, reconcile against the spike, print the two
        summary lines and write the manifest again. The verdict is the last
        thing written, so the file a reader opens already carries it."""
        # Nothing may print after the summary, and nothing is in flight now.
        self.stall.stop()
        # A terminate box a crash left behind (one the recovery could not
        # answer in time) is answered or named before the summary.
        self.stall.leftover_terminate_box()
        manifest["error_classes"] = classify_errors(
            manifest.get("errors"), manifest.get("reports"),
            manifest.get("report_types"))
        reconciliation = reconcile(
            manifest, self.spike_result, self.spike_file, store=self.store)
        manifest["reconcile"] = reconciliation
        if not isinstance(self.spike_result, dict):
            self.printer.not_reconciled()
        elif reconciliation["restrictions"]:
            self.printer.partial_not_reconciled(reconciliation["restrictions"])
        else:
            self.printer.reconcile(
                reconciliation["matched"], reconciliation["total"],
                reconciliation["mismatched"], reconciliation["excused"])
        self.printer.crosscheck(reconciliation.get("journal"),
                                reconciliation.get("trial_balance"),
                                reconciliation.get("trial_balance_cash"))
        self.printer.error_classes(manifest["error_classes"])
        failures = crosscheck_failures(manifest)
        if failures:
            self.printer.crosscheck_failed(failures)
        # The child-validity gate's own line, on every run that planned
        # reports (a root that predates the plan claims nothing).
        if isinstance(manifest.get("report_plan"), dict):
            self.printer.child_validity(
                run_child_validity(reports.child_validity_coverage(),
                                   manifest))
        unmeasured = unmeasured_column_types(manifest)
        if unmeasured:
            self.printer.columns_unmeasured(unmeasured)
        broken = {name: [column for column in item.get(
                      "columns_required_broken") or ()
                      if column in crosscheck.READ_COLUMNS]
                  for name, item in (manifest.get("report_types")
                                     or {}).items()
                  if isinstance(item, dict)
                  and item.get("columns_required_broken")}
        broken = {name: columns for name, columns in broken.items()
                  if columns and _PRINT_TYPE_RE.match(str(name))}
        if broken:
            self.printer.required_broken(broken)
        empty = records_without_content(manifest)
        # Always a key of the manifest ({} when no type came back empty), so
        # a reader sees the proof, or its absence, without re-deriving it.
        proof = empty_shell_proof(manifest)
        manifest["records_without_content"] = proof
        if empty:
            self.printer.records_without_content(empty, proof)
        # Recomputed from the sidecar and the records on every finish,
        # always a key ({} when no slice was judged).
        emptiness = report_emptiness(self.store, manifest)
        manifest["report_emptiness"] = emptiness
        self.printer.report_emptiness(emptiness)
        # The same, for the modified-date answers' own subtitles.
        filters = report_filter_checks(self.store.load_report_sidecar())
        manifest["report_filter"] = filters
        self.printer.report_filter(filters)
        # Named again at the END, because the pre-flight line that named
        # them is thousands of lines further up by now.
        if isinstance(manifest.get("report_plan"), dict):
            held = reports.required_child_needs()
            if held:
                self.printer.held_back({name: child for name, (child, _source)
                                        in held.items()})
        for kind in ("ours", "unclassified", "documented"):
            names = our_refusal_types(manifest, kind)
            if names:
                self.printer.our_refusals(names, kind)
        gaps = unnamed_refusal_types(manifest)
        if gaps:
            self.printer.column_probe_gap(gaps)
        changed = columns_changed_types(manifest)
        if changed:
            self.printer.columns_changed(changed, sum(
                (manifest.get("report_types") or {})[name].get(
                    "columns_mismatched") or 0 for name in changed))
        # The completeness verdict is the last line and a key of its own, so
        # a reader of manifest.json sees it without re-deriving it. exit_code
        # recomputes it from the same function rather than trusting the key.
        manifest["unverified"] = unverified_claims(manifest)
        if manifest["unverified"]:
            self.printer.unverified(manifest["unverified"])
        self.store.write_manifest(manifest)
        return manifest

    def run_attachments(self):
        self.printer.section("attachments")
        started = time.monotonic()
        mode = self.args.attachments
        company_file = self.holder.company_file
        summary = {"mode": mode, "roots": 0, "txn_folders": 0, "files": 0,
                   "bytes": 0, "errors": 0, "probe": []}
        if mode == "skip":
            self.printer.slice("attachments", mode, 0,
                               time.monotonic() - started, unit="files")
            return summary
        try:
            summary["probe"] = spike.probe_attachments(
                company_file, self.public_root)
            roots = attachment_roots(company_file, self.public_root)
        except OSError as exc:
            self.record_error("attachments", exc)
            self.printer.slice("attachments", mode, 0,
                               time.monotonic() - started, unit="files")
            return summary
        summary["roots"] = len(roots)
        index_path = os.path.join(self.store.attachments_dir(), "index.ndjson")
        os.makedirs(self.store.attachments_dir(), exist_ok=True)
        with open(index_path, "w", encoding="utf-8") as index:
            for root in roots:
                for folder in spike._find_under(
                        root, 4, ATTACHMENT_SUBFOLDERS):
                    self._index_folder(folder, index, summary, mode)
        self.printer.slice("attachments", mode, summary["files"],
                           time.monotonic() - started, unit="files")
        return summary

    def _index_folder(self, folder, index, summary, mode):
        """One Txn/ or Inbox/ folder under an attachment root."""
        if os.path.basename(folder).lower() == "inbox":
            self._index_files(folder, None, index, summary, mode)
            return
        for name in spike._listdir(folder):
            child = os.path.join(folder, name)
            if not spike._is_real_dir(child):
                continue
            summary["txn_folders"] += 1
            txn_id = decode_txn_folder(name)
            if txn_id is None:
                # Keep the files, but say so: the folder name did not decode,
                # so the record they belong to is unknown. The name itself is
                # company data and stays out of the manifest.
                summary["errors"] += 1
                self.record_error(
                    "attachments",
                    message="a Txn folder name did not decode to a TxnID")
            self._index_files(child, txn_id, index, summary, mode)

    def _index_files(self, directory, txn_id, index, summary, mode):
        target_dir = os.path.join(
            self.store.attachments_dir(),
            _safe_part(txn_id) if txn_id else "_unlinked")
        for dirpath, _dirs, names in os.walk(directory):
            for name in sorted(names):
                source = os.path.join(dirpath, name)
                relative = os.path.relpath(source, directory).replace(os.sep, "/")
                try:
                    if mode == "copy":
                        destination = os.path.join(target_dir, relative)
                        size, digest = copy_and_hash(source, destination)
                        if sha256_of(destination) != digest:
                            with contextlib.suppress(OSError):
                                os.remove(destination)
                            summary["errors"] += 1
                            self.record_error(
                                "attachments",
                                message="sha256 mismatch after copying a file")
                            continue
                    else:
                        size = os.path.getsize(source)
                        digest = sha256_of(source)
                except OSError as exc:
                    summary["errors"] += 1
                    self.record_error("attachments", exc)
                    continue
                index.write(json.dumps(
                    {"txn_id": txn_id, "file": relative, "bytes": size,
                     "sha256": digest}, ensure_ascii=False) + "\n")
                summary["files"] += 1
                summary["bytes"] += size

    def write_manifest(self, attachments=None, partial=False):
        """manifest.json, rewritten atomically after every slice: a kill can
        lose at most the slice in flight."""
        manifest = {
            "tool_version": TOOL_VERSION,
            "started_at": self.started_at,
            "finished_at": None if partial else _now(),
            "seconds_total": round(time.monotonic() - self.started, 1),
            "qbxml_version": self.version,
            "qbxml_requested": self.args.qbxml,
            "host": self.host,
            "company_file": spike._file_name(self.holder.company_file) or None,
            "arguments": {
                "only": list(self.args.only or ()),
                "limit": self.args.limit,
                "from_year": self.args.from_year,
                "to_year": self.args.to_year,
                "attachments": self.args.attachments,
                "resumed": bool(self.args.resume),
                "company_file_path": self.holder.accepted_path,
                "gap_variants": bool(
                    getattr(self.args, "gap_variants", False)),
                # Whether this invocation re-asked recorded refusals. It is
                # deliberately NOT a RESTRICTION_ARGUMENTS entry: unlike
                # --gap-variants it reads no record type twice, so it
                # narrows nothing, and the reconciliation and the absence
                # checks still judge the run.
                "retry_refused": bool(
                    getattr(self.args, "retry_refused", False)),
                # What the liveness watch was set to, so a run with no STALL
                # line in its log cannot be mistaken for a watched one when
                # the watch was off. Not a RESTRICTION_ARGUMENTS entry either:
                # it sends no request and reads no record.
                "stall_seconds": int(
                    getattr(self.args, "stall_seconds",
                            DEFAULT_STALL_SECONDS) or 0),
                # Whether a crash dialog is dismissed and a stuck
                # QuickBooks ended by the run itself. Not a restriction: it
                # sends no request and reads no record.
                "auto_recover": bool(getattr(self.args, "auto_recover",
                                             True)),
            },
            "slices_source": self.args.slices_source,
            "sessions_opened": self.holder.opens,
            "sessions_reopened": getattr(self.holder, "reopens", 0),
            "records_total": sum(
                entry["records"] for entry in self.types.values()),
            "types": self.types,
            "reports": self.reports,
            "report_types": self.report_types,
            "report_plan": self.report_run,
            # The reasons this run RECORDED and nothing can recompute from the
            # manifest (the fiscal-year verdict), plus the ones already DECIDED
            # while it runs (`in_flight_unverified`: the probe's unfinished
            # column measurements and the request cap). `finish()` replaces the
            # key with `unverified_claims()`, which keeps them and adds the
            # absences it recomputes itself.
            #
            # The in-flight half is here because the partial manifest is the
            # ONLY thing an unattended multi-hour run shows while it runs:
            # without it the manifest would read `unverified: []` while
            # report types already hold an empty accepted column set. The
            # exit code does not depend on it -- the verdict recomputes it --
            # but the reasons would be invisible for the hours that matter.
            "unverified": in_flight_unverified(
                {"report_plan": self.report_run,
                 "report_types": self.report_types},
                self.unverified),
            "attachments": attachments or {
                "mode": self.args.attachments, "roots": 0, "txn_folders": 0,
                "files": 0, "bytes": 0, "errors": 0, "probe": [],
            },
            "errors": self.errors,
        }
        self.store.write_manifest(manifest)
        return manifest


# ---------------------------------------------------------------------------
# Reconciliation against the spike's independent counts
# ---------------------------------------------------------------------------

_SPIKE_TYPE_RE = re.compile(r"^[A-Za-z][A-Za-z0-9]{0,39}\Z")

# Every reason a difference is allowed to be, spelled out once. A note is one
# of these strings and nothing else, so the manifest cannot grow free text.
NOTES = {
    "no_baseline": "the spike could not count this type, so there is no "
                   "baseline to compare with",
    "count_failed": "the spike's count of this type failed in transport (no "
                    "status code from QuickBooks), so the type is not "
                    "verified: count again",
    "errored": "the extraction recorded an error entry for this type while "
               "the spike did have a count for it",
    "txn_tally": "the baseline is the cross-type TransactionQuery tally, "
                 "which can skip non-posting types and return more than one "
                 "row per transaction",
    "never_attempted": "the extractor never attempted this type",
}
# The only reason that excuses a difference, i.e. that keeps it out of the
# exit code: the spike itself could not count that type, so there is no
# baseline for the comparison to be wrong about. Everything else is a
# mismatch a human has to look at — the known-gap list excuses an *error
# entry* (error_class), never a missing record: once the spike does produce a
# count for a gap type, a short extraction of it is a real gap.
EXCUSING_NOTES = frozenset({"no_baseline"})

# An extraction narrowed by one of these is not a completeness claim, so
# there is nothing for the spike's totals to verify: the reconciliation is
# not run at all and says so. Reconciling it instead would mean excusing
# every type it did not cover, which costs the exit code its meaning — and
# the exit code is the only thing an unattended overnight run leaves behind.
# The flags are read out of the manifest's own `arguments`, so a
# `--reports-only` run judges the extraction that wrote the root, not itself.
# --gap-variants is here for the opposite reason to the other four: it does
# not narrow the extraction, it reads a type SEVERAL TIMES OVER (GAP_VARIANTS
# above), so the type's record count is a deliberate multiple of the spike's
# and reconciling it would report a mismatch for a run that did more, not
# less. Either way the run is not a completeness claim, which is exactly what
# this table means.
RESTRICTION_ARGUMENTS = (
    ("only", "--only"), ("limit", "--limit"),
    ("from_year", "--from-year"), ("to_year", "--to-year"),
    ("gap_variants", "--gap-variants"),
)
RESTRICTION_FLAGS = frozenset(flag for _key, flag in RESTRICTION_ARGUMENTS)
NO_SPIKE_SUMMARY = "reconcile: no spike result, nothing reconciled"
PARTIAL_SUMMARY = "reconcile: partial extraction (%s), not reconciled"


def restrictions_of(manifest, spike_result=None):
    """The flags that narrowed the extraction this manifest describes.

    A year window is only a restriction while it is narrower than the span
    the spike saw: `--from-year 2000 --to-year 2028` on a file whose first
    transaction is 2001 and whose last is 2027 covers everything, and
    refusing to reconcile that run would throw away the only check there is.
    Without spike dates to compare against, any explicit year counts as a
    restriction.
    """
    arguments = manifest.get("arguments") or {}
    first, last = overall_years(spike_dates(spike_result)) or (None, None)
    found = []
    for key, flag in RESTRICTION_ARGUMENTS:
        value = arguments.get(key)
        if value is None or value == [] or value is False:
            continue
        if key == "from_year" and first is not None and value <= first:
            continue
        if key == "to_year" and last is not None and value >= last:
            continue
        found.append(flag)
    return found


def spike_baseline(result):
    """{type: (count or None, "counts" | "transactions")} from a spike result.

    `counts` (the per-type queries) is preferred wherever it has a number;
    the TransactionQuery tally under `transactions` is the fallback. A type
    whose spike query errored has no number at all and comes back as None —
    the spike result stores `count: null` for it.
    """
    if not isinstance(result, dict):
        return {}
    counts = result.get("counts")
    transactions = result.get("transactions")
    counts = counts if isinstance(counts, dict) else {}
    transactions = transactions if isinstance(transactions, dict) else {}
    # The tally is keyed by TxnType, which spells two payroll queries
    # differently (`spike.TALLY_TXN_TYPE`): `LiabilityAdjustment` is
    # PayrollLiabilityAdjustment's, `YTDAdjustment`
    # PayrollYearToDateAdjustment's. Read raw, they would become baseline types
    # of their own that no target reads -- a false `never_attempted` on a file
    # with payroll adjustments.
    transactions = spike.tally_by_query(transactions)
    baseline = {}
    for name in sorted(set(counts) | set(transactions)):
        if not _SPIKE_TYPE_RE.match(str(name)):
            continue
        for source, entries in (("counts", counts),
                                ("transactions", transactions)):
            entry = entries.get(name)
            count = entry.get("count") if isinstance(entry, dict) else None
            if isinstance(count, bool) or not isinstance(count, int):
                continue
            baseline[name] = (count, source)
            break
        else:
            baseline[name] = (
                None, "counts" if name in counts else "transactions")
    return baseline


def spike_record_count(result):
    """How many records a spike result counted (the sum of every type's
    `spike_baseline` count), or None when it carries no count at all -- the
    input of the record phase's rough estimate."""
    counts = [count for count, _source in spike_baseline(result).values()
              if count is not None]
    return sum(counts) if counts else None


def txn_bearing_types():
    """The type names whose records carry a `TxnID`, derived from the registry.

    `SLICED_FAMILIES` is the two transaction families, so this grows with
    `qbxml.QUERY_REGISTRY` exactly like `spike.COUNT_TARGETS` does, so a
    hand-written concatenation cannot leave a transaction type without a
    baseline.
    """
    return tuple(target.name for target in TARGETS
                 if target.family in SLICED_FAMILIES)


def record_months(store):
    """({month: transactions dated in it}, {month: last modified in it}).

    R5's probe periods (`report_requests.probe_periods`) come from the
    run's OWN records, not from a hand-picked date: a probe answer with no
    row cannot show QuickBooks' column-map fault, so the probe asks the
    months that hold the most. Read from the NDJSON the record phase wrote
    (`TxnDate` and `TimeModified`, months only -- nothing else is kept). A
    type with no NDJSON is skipped: an empty result is the caller's
    fallback, never an error.
    """
    by_date, by_change = collections.Counter(), collections.Counter()
    for name in txn_bearing_types():
        try:
            for record in store.ndjson_records(name):
                data = record.get("data") if isinstance(record, dict) else None
                if not isinstance(data, dict):
                    continue
                for field, counter in (("TxnDate", by_date),
                                       ("TimeModified", by_change)):
                    value = data.get(field)
                    if isinstance(value, str) and _DATE_RE.match(value[:10]):
                        counter[value[:7]] += 1
        except (OSError, ValueError):
            continue
    return dict(by_date), dict(by_change)


# Why the Cash GeneralLedger went out per fiscal quarter instead of
# row-sized (`cash_ledger_month_rows`), as the manifest and the run's line
# spell it.
CASH_SLICING_RECORDS = "records"
CASH_SLICING_NO_RECORDS = "no_records"
CASH_SLICING_UNREADABLE = "records_unreadable"
# Records narrowed on purpose (`--limit`, `--only`), or a transaction type the
# record phase did not finish -- its months would be forecast short and sliced
# too wide (a whole fiscal year in one request is the crash-prone class:
# hundreds of seconds and tens of MB of response).
CASH_SLICING_NARROWED = "records_narrowed"
CASH_SLICING_INCOMPLETE = "records_incomplete"
CASH_SLICING_SOURCES = (CASH_SLICING_RECORDS, CASH_SLICING_NO_RECORDS,
                        CASH_SLICING_UNREADABLE, CASH_SLICING_NARROWED,
                        CASH_SLICING_INCOMPLETE)
# The record narrowings that leave the forecast short of the file.
_FORECAST_NARROWING = ("limit", "only")
# The element whose entries a payment applies to other transactions: a cash
# posting per applied transaction, carrying that transaction's TxnID (not a
# TxnLineID).
_APPLIED_TO = "AppliedToTxnRet"


def _posting_lines(node, key=None):
    """Lines of one transaction record that can post: every aggregate that
    carries a `TxnLineID` (a line, a line group, a journal line) and every
    `AppliedToTxnRet` entry, at any depth."""
    if isinstance(node, list):
        return sum(_posting_lines(item, key) for item in node)
    if not isinstance(node, dict):
        return 0
    count = 1 if ("TxnLineID" in node or key == _APPLIED_TO) else 0
    for name, value in node.items():
        if isinstance(value, (dict, list)):
            count += _posting_lines(value, name)
    return count


def _txn_type_incomplete(name, entry):
    """True when a transaction type's manifest entry says its record phase
    did not finish: a planned slice not `done`, or a slice in error. A
    `KNOWN_GAPS` type is never incomplete here: QuickBooks refuses it for
    the file's own state (e.g. TransferInventory 3250), so it has
    no records to forecast either way, and an error of another code fails
    the run on its own (`unexpected`)."""
    if name in KNOWN_GAPS or not isinstance(entry, dict):
        return False
    slices = entry.get("slices") or {}
    planned = entry.get("planned_slices") or []
    if not isinstance(slices, dict) or not slices:
        # `run_type` writes the entry with `slices: {}`
        # BEFORE the first slice, so a session killed then leaves a type
        # that planned slices and recorded none -- unfinished, not empty.
        # An entry with no plan either carries only counts: nothing to
        # judge by, and the NDJSON check of the caller still applies.
        return bool(planned)
    if any(not isinstance(slices.get(label), dict)
           or slices[label].get("status") != "done" for label in planned):
        return True
    return any(isinstance(item, dict) and item.get("status") not in
               (None, "done") for item in slices.values())


def _record_phase_incomplete(manifest, require_finished):
    """True when the root's manifest says its record phase did not run to the
    end, so the Cash forecast would come out short (an over-wide Cash slice
    is the crash-prone class).

      * `finished_at` null on a root whose record phase ran in ANOTHER
        invocation (`require_finished`: a `--reports-only` root; inside one
        `run()` the partial manifest's null is this very invocation) and
        no `reports` / `report_plan` either;
      * a transaction type that planned slices and recorded none
        (`_txn_type_incomplete`);
      * a transaction type with no entry at all -- never started -- unless
        it is a `KNOWN_GAPS` type.

    A manifest with no `types` at all says nothing about records (a root
    whose records live elsewhere): the NDJSON check decides there."""
    types = (manifest or {}).get("types")
    if not isinstance(types, dict) or not types:
        return False
    # `finished_at` is written only at the very end, so a
    # root killed in its REPORT phase has it null too; `run()` writes
    # `reports` / `report_plan` only after its record loop, so either one
    # is the evidence that the record phase ended.
    if (require_finished and (manifest or {}).get("finished_at") is None
            and not (manifest or {}).get("reports")
            and not (manifest or {}).get("report_plan")):
        return True
    return any(name not in KNOWN_GAPS and name not in types
               for name in txn_bearing_types())


def cash_ledger_month_rows(store, manifest=None, require_finished=True):
    """({`YYYY-MM`: posting lines}, why) -- the Cash GeneralLedger's row
    forecast source (`report_requests.row_sized_slices`).

    **The extracted transactions**, not the Journal slices or the posting
    pass: the records are on disk before the report phase starts, so the
    whole plan -- its size against the cap and its keys -- is known before
    the first report request, and a resume or `cash_ledger_planned_keys`
    derives the same slices from the same files. The Journal is asked in
    the same report phase (its rows would arrive mid-plan, after the cap's
    pre-flight), and the posting pass is one row per transaction (Cash rows
    per transaction vary widely -- no stable factor). A transaction's lines are
    what it posts: 1 (its header: the bank, A/R or A/P side) + every aggregate
    carrying a `TxnLineID` + every `AppliedToTxnRet` (`_posting_lines`),
    counted by `TxnDate` month. On large company files Cash data rows per
    counted line stay close to 1, and no month with a Cash row lacks a record.

    `(None, CASH_SLICING_NO_RECORDS)` when no transaction NDJSON is in the
    root (a `--reports-only` root whose records live elsewhere) and
    `(None, CASH_SLICING_UNREADABLE)` when one does not parse: the caller
    then plans fiscal quarters and says so. A type with no NDJSON is a type
    with no records here (`record_months`' rule) -- unless the root's
    manifest (`manifest`, else the store's own) counts records for it or
    says its record phase did not finish: `(None, CASH_SLICING_INCOMPLETE)`.
    A root read with `--limit` or `--only` holds a sample,
    not the file: `(None, CASH_SLICING_NARROWED)` -- with `--limit N` every
    FY would otherwise forecast N records and go out as ONE request. All
    of it is read from the root, so a resume and `cash_ledger_planned_keys`
    answer the same. Counts only.
    """
    if manifest is None:
        manifest = store.load_manifest()
    arguments = (manifest or {}).get("arguments") or {}
    if any(arguments.get(key) not in (None, [], False, 0)
           for key in _FORECAST_NARROWING):
        return None, CASH_SLICING_NARROWED
    if _record_phase_incomplete(manifest, require_finished):
        return None, CASH_SLICING_INCOMPLETE
    types = (manifest or {}).get("types") or {}
    months, read = collections.Counter(), False
    for name in txn_bearing_types():
        try:
            for record in store.ndjson_records(name):
                read = True
                data = record.get("data") if isinstance(record, dict) else None
                if not isinstance(data, dict):
                    continue
                value = data.get("TxnDate")
                if isinstance(value, str) and _DATE_RE.match(value[:10]):
                    months[value[:7]] += 1 + _posting_lines(data)
        except OSError:
            entry = types.get(name)
            records = entry.get("records") if isinstance(entry, dict) else 0
            if (isinstance(records, int) and not isinstance(records, bool)
                    and records > 0) or _txn_type_incomplete(name, entry):
                return None, CASH_SLICING_INCOMPLETE
            continue
        except ValueError:
            return None, CASH_SLICING_UNREADABLE
        if _txn_type_incomplete(name, types.get(name)):
            return None, CASH_SLICING_INCOMPLETE
        read = True
    if not read:
        return None, CASH_SLICING_NO_RECORDS
    return dict(months), CASH_SLICING_RECORDS


def record_event_span(store):
    """(earliest, latest) date a transaction was created or modified, or None.

    AuditTrail's window: QuickBooks' audit trail is
    filtered on when a transaction was entered or changed, not on its
    `TxnDate`, so a slice grid laid on the TxnDate span misses every later
    edit of a dormant file. Read from the run's own NDJSON (`TimeCreated`
    and `TimeModified`, dates only -- nothing else is kept); None when the
    root holds no such record (`--reports-only` on a root whose records live
    elsewhere), and the window then still runs through today.
    """
    earliest = latest = None
    for name in txn_bearing_types():
        try:
            for record in store.ndjson_records(name):
                data = record.get("data") if isinstance(record, dict) else None
                if not isinstance(data, dict):
                    continue
                for field in ("TimeCreated", "TimeModified"):
                    value = data.get(field)
                    if not (isinstance(value, str)
                            and _DATE_RE.match(value[:10])):
                        continue
                    day = value[:10]
                    try:
                        datetime.date.fromisoformat(day)
                    except ValueError:
                        continue
                    earliest = day if earliest is None else min(earliest, day)
                    latest = day if latest is None else max(latest, day)
        except (OSError, ValueError):
            continue
    return None if earliest is None else (earliest, latest)


def extracted_txn_index(store, manifest):
    """({TxnID: type name}, [types that could not be read], [types read]).

    The record side of the Journal cross-check, read back from the NDJSON the
    run wrote -- not from the manifest's counts, because the question is which
    transactions we hold, not how many.

    Only a record's OWN top-level `TxnID` is taken. A transaction read with
    `IncludeLinkedTxns` carries `LinkedTxn` children with other
    transactions' ids, and counting those would make the cross-check agree
    about transactions we never read a record of -- the exact failure this
    check exists to find.

    A type whose records the manifest counts and whose NDJSON cannot be read
    is named rather than skipped: the forward direction would otherwise
    report every one of its transactions as unknown to our queries. The third
    value is the types that DID read, which is what tells a root whose
    records are simply not there (a `--reports-only` root) from one whose
    records are there and broken.
    """
    types = manifest.get("types") or {}
    index, unreadable, read = {}, [], []
    for name in txn_bearing_types():
        entry = types.get(name)
        records = entry.get("records") if isinstance(entry, dict) else None
        if not isinstance(records, int) or isinstance(records, bool) \
                or records <= 0:
            continue
        try:
            for record in store.ndjson_records(name):
                data = record.get("data")
                txn_id = data.get("TxnID") if isinstance(data, dict) else None
                if isinstance(txn_id, str) and txn_id:
                    index[txn_id] = name
        except (OSError, ValueError):
            unreadable.append(name)
        else:
            read.append(name)
    return index, unreadable, read


def transaction_row_content(store, manifest, index):
    """{type: TxnIDs added} from TransactionQuery rows, for empty-shell types.

    A type whose records came back EMPTY (`records_without_content`: Rock
    Castle's 79 Paycheck and 44 PayrollLiabilityCheck shells carry no
    TxnID at all) has its content in TransactionQuery's rows
    (json/Transaction.ndjson, `TransactionDetailLevelFilter All`), which the
    same run extracted. For exactly those types, the rows' TxnIDs of the
    type's own TxnType (`spike.tally_txn_type`) are added to `index` as that
    type's, so R3 compares the Journal with content the run DID read -- and
    the journal section says so. Every other journal-only TxnID stays a
    failure."""
    empty = records_without_content(manifest)
    types = manifest.get("types") or {}
    # Only a type whose EVERY record came
    # back empty -- a partly empty type still carries TxnIDs of its own,
    # and the rows would excuse more than the shells -- and never more
    # TxnIDs than it has empty records.
    wanted = {}
    for name, count in empty.items():
        entry = types.get(name)
        records = entry.get("records") if isinstance(entry, dict) else None
        if name in txn_bearing_types() and records == count:
            wanted[spike.tally_txn_type(name)] = name
    wanted.pop(None, None)
    if not wanted:
        return {}
    found = collections.defaultdict(set)
    try:
        for record in store.ndjson_records(TRANSACTION_ROWS_TYPE):
            data = record.get("data") if isinstance(record, dict) else None
            if not isinstance(data, dict):
                continue
            name = wanted.get(data.get("TxnType"))
            txn_id = data.get("TxnID")
            if (name is None or not isinstance(txn_id, str) or not txn_id
                    or txn_id in index):
                continue
            found[name].add(txn_id)
    except (OSError, ValueError):
        # Read part-way: nothing was added to `index` yet, so it stands.
        return {}
    added = {}
    for name, ids in found.items():
        if len(ids) > empty[name]:
            # More transactions in the rows than shells: not the shells'.
            continue
        for txn_id in ids:
            index[txn_id] = name
        added[name] = len(ids)
    return dict(sorted(added.items()))


# The TransactionQuery target, whose rows carry the line-level content.
TRANSACTION_ROWS_TYPE = "Transaction"


def extracted_accounts(store, manifest):
    """(the account-name index, how many leaf names were ambiguous).

    The join between a rendered account name and a posting goes through our
    own `Account` records (`crosscheck.account_index`), so it does not depend
    on two reports spelling the same account the same way.
    """
    entry = (manifest.get("types") or {}).get("Account")
    records = entry.get("records") if isinstance(entry, dict) else None
    if not isinstance(records, int) or isinstance(records, bool) \
            or records <= 0:
        return {}, 0
    try:
        return crosscheck.account_index(store.ndjson_records("Account"))
    except (OSError, ValueError):
        return {}, 0


def extracted_account_types(store, manifest):
    """{account key: (AccountType, SpecialAccountType)} from the same
    `Account` records (`crosscheck.account_types`): what R2 and R2-Cash
    classify each account by for QuickBooks' virtual year-end close. Empty
    when the root holds no readable Account record."""
    entry = (manifest.get("types") or {}).get("Account")
    records = entry.get("records") if isinstance(entry, dict) else None
    if not isinstance(records, int) or isinstance(records, bool) \
            or records <= 0:
        return {}
    try:
        return crosscheck.account_types(store.ndjson_records("Account"))
    except (OSError, ValueError):
        return {}


def _planned_identity(slices, key, line):
    """(planned key, planned label) for one sidecar line.

    A sub-slice is stored under `<planned key>_<label>` and records its
    IMMEDIATE parent in `split_of`, so the planned slice's own label --
    which is what rebuilds its key -- comes from the top of that chain and is
    never cut out of the key by hand. The chain is walked to its top (one
    step would stop a quarter -> month -> week split at the month, which no
    plan spells), bounded by the ladder's own depth limit so a corrupt cycle
    cannot loop.
    """
    for _step in range(report_requests.MAX_SUB_SLICE_DEPTH + 1):
        parent = line.get("split_of")
        if not (isinstance(parent, str) and parent in slices):
            break
        key, line = parent, slices[parent]
    return key, line.get("label")


def _not_checked(reason):
    """A cross-check section for a run that had nothing to check."""
    return {"checked": False, "reason": reason, "reasons": []}


def posting_classification():
    """Whether the posting pass's classification can be obtained, and why not.

    The posting set is QuickBooks' own answer, read off the Journal's two
    `ReportPostingStatusFilter` passes. Whether that is possible is not a
    judgement made here: it is read from the measured child-validity table,
    which records QuickBooks' own 3151 refusal. If a company file accepts the
    element, a regenerated table says so and the classification comes back
    with no code change.

    It deliberately reads the EFFECTIVE plan rather than the table directly:
    what matters to a reader of a Journal slice is whether the plan that
    wrote it could fan the child out, and `effective_plan()` is the one
    authority on that.
    """
    for entry in reports.effective_plan():
        if entry.report_type != JOURNAL_REPORT_TYPE:
            continue
        if len(entry.extra.get(POSTING_CHILD) or ()) > 1:
            return {"available": True}
        break
    code = (reports.REFUSED_CHILD_VALUES.get(JOURNAL_REPORT_TYPE) or {}).get(
        (POSTING_CHILD, crosscheck.POSTING_PASSES[0]))
    return {"available": False, "reason": _POSTING_REFUSED_REASON,
            "code": code}


def cross_checks(manifest, store, restricted=False):
    """R3's Journal cross-check (with the posting pass) and R2's TrialBalance
    comparison.

    This is the first comparison in this tool that crosses the line the
    count reconciliation cannot: `reconcile()` compares our counts with the
    spike's, and both come from the same family of queries, so it proves we
    read as many records as the spike counted. Here QuickBooks' own rendered
    ledger is the other side.

    It is skipped, with its reason, in exactly three cases -- and none of
    them reads as agreement:

      * no extract root was given (a caller with nothing to read back);
      * the extraction was narrowed, so it is not a completeness claim and a
        Journal full of transactions we deliberately did not read would be a
        wall of false findings;
      * the extraction holds no transaction at all, so there is no forward
        direction to judge. That case is not a hole: a run that read no
        transaction is already a count mismatch on every transaction type,
        which fails it one line above.

    Everything else -- an empty Journal slice, one with no `TxnID` column, a
    missing TrialBalance -- is a reason in the section and a failure of the
    run (`crosscheck.FAILURE_REASONS`).
    """
    if store is None:
        return {"journal": _not_checked("no_root"),
                "trial_balance": _not_checked("no_root"),
                "trial_balance_cash": _not_checked("no_root")}
    if restricted:
        return {"journal": _not_checked("partial_extraction"),
                "trial_balance": _not_checked("partial_extraction"),
                "trial_balance_cash": _not_checked("partial_extraction")}
    # A root whose manifest has no `report_plan` at all was written before
    # the report plan existed, so it never asked for a Journal and never gave
    # a non-answer. The distinction is the refused-versus-skipped rule one
    # level up: a complete run reading red for a check that did not exist
    # when it ran teaches an operator to ignore the exit code. A root that
    # DID plan reports and has no Journal slice is the other case and still
    # fails (`journal_no_slices`).
    if not isinstance(manifest.get("report_plan"), dict):
        return {"journal": _not_checked("no_report_plan"),
                "trial_balance": _not_checked("no_report_plan"),
                "trial_balance_cash": _not_checked("no_report_plan")}
    index, unreadable, read = extracted_txn_index(store, manifest)
    from_rows = transaction_row_content(store, manifest, index)
    if not index:
        # Two cases, kept apart because they say different things. A root
        # that carries NO transaction NDJSON at all is a root whose records
        # live elsewhere -- `--reports-only` on a finished root is exactly
        # that, and it never claimed to hold them. A root whose files read
        # and hold no transaction is a company file with none.
        reason = ("records_absent" if unreadable and not read
                  else "nothing_extracted")
        return {"journal": _not_checked(reason),
                "trial_balance": _not_checked(reason),
                "trial_balance_cash": _not_checked(reason)}
    findings = []

    def emit(reason, identifier):
        if len(findings) < CROSSCHECK_FINDINGS_LIMIT:
            findings.append((reason, identifier))

    slices = store.load_report_sidecar()
    classification = posting_classification()
    journal = crosscheck.JournalCrossCheck(classification)
    trial_balance_slices = []
    ledger = crosscheck.CashLedger()
    cash_keys = None
    for key in sorted(slices):
        line = slices[key]
        if line.get("status") != "done" or superseded_sub_slice(line):
            # A period child of a point-in-time slice (an older split of a
            # TrialBalance) is another date's balance, not the parent's.
            continue
        type_name = line.get("type")
        if type_name not in (JOURNAL_REPORT_TYPE, TRIAL_BALANCE_REPORT_TYPE,
                             CASH_LEDGER_REPORT_TYPE):
            continue
        payload = _load_report(store, key, line.get("columns"), line)
        if type_name == TRIAL_BALANCE_REPORT_TYPE:
            trial_balance_slices.append((key, line, payload))
            continue
        planned_key, planned_label = _planned_identity(slices, key, line)
        if type_name == CASH_LEDGER_REPORT_TYPE:
            # Only a key this plan spells is summed. A root resumed
            # under another plan keeps that plan's `done` lines (months
            # beside quarters), and summing both counts the same postings
            # twice. Rebuilding the key from the line's own label cannot
            # tell them apart -- any well-formed label rebuilds itself -- so
            # the planned keys are the plan's own over the root's grid.
            if cash_keys is None:
                cash_keys = cash_ledger_planned_keys(manifest, store)
            ledger.add_slice(key, payload, basis=line.get("basis"),
                             to_date=line.get("to"),
                             planned=planned_key in cash_keys)
            continue
        # The INTENT registry first, then the effective plan. A root may have
        # been written while `ReportPostingStatusFilter` was still sent, and
        # its keys still carry the pass -- which still means what it meant,
        # so it must not be read as an unfiltered slice. A key the registry
        # cannot spell is then checked against the plan this code would send
        # now: that one really is the unfiltered Journal. Only a key NEITHER
        # spells is unattributable, and that is the one case
        # `journal_pass_unknown` is about.
        posting, matched = report_requests.fan_out_identity(
            planned_key, type_name, planned_label, line.get("basis"),
            POSTING_CHILD, entries=reports.RUN_PLAN)
        if not matched:
            posting, matched = report_requests.fan_out_identity(
                planned_key, type_name, planned_label, line.get("basis"),
                POSTING_CHILD)
        journal.add_slice(key, payload, basis=line.get("basis"),
                          posting=posting, to_date=line.get("to"),
                          planned=matched)
    if not journal.counts["slices"]:
        journal_section = _not_checked("no_journal_slices")
        journal_section["reasons"] = [{"reason": "journal_no_slices",
                                       "count": 1}]
    else:
        journal_section = journal.result(index, findings=emit)
        # Say where an empty-shell type's transactions were matched.
        journal_section["extracted_from_transaction_rows"] = from_rows
        block, reasons = posting_pass_check(store, manifest,
                                            journal.txn_ids(), emit)
        journal_section["posting_pass"] = block
        journal_section["reasons"] = journal_section["reasons"] + \
            crosscheck._reason_list(reasons)
    if unreadable:
        journal_section["reasons"] = journal_section["reasons"] + [
            {"reason": "records_unreadable", "count": len(unreadable)}]
        journal_section["unreadable_types"] = sorted(unreadable)
    accounts, ambiguous = extracted_accounts(store, manifest)
    types = extracted_account_types(store, manifest)
    check = crosscheck.TrialBalanceCheck(accounts, journal.account_months,
                                         account_types=types)
    grid = (manifest.get("report_plan") or {}).get("grid") or {}
    for key, line, payload in trial_balance_slices:
        check.add_slice(key, payload, basis=line.get("basis"),
                        from_date=line.get("from"), to_date=line.get("to"),
                        grid_start=grid.get("from"), emit=emit)
    trial_balance = check.result()
    trial_balance["accounts"]["ambiguous_names"] = ambiguous
    trial_balance_cash = cash_trial_balance(
        ledger, accounts, ambiguous, trial_balance_slices, grid, emit,
        account_types=types)
    written = store.write_crosscheck_findings(findings)
    journal_section["findings"] = {
        "file": (written or {}).get("file"),
        "lines": (written or {}).get("lines") or 0,
        "truncated": len(findings) >= CROSSCHECK_FINDINGS_LIMIT,
    }
    return {"journal": journal_section, "trial_balance": trial_balance,
            "trial_balance_cash": trial_balance_cash}


def posting_pass_check(store, manifest, journal_txns, emit):
    """Every transaction QuickBooks itself says POSTS (the posting pass,
    `POSTING_PASS_TYPE`) must be in some Journal slice.

    ({"status", "txns", "in_journal", "absent"}, {reason: count}). The
    absent TxnIDs go to the findings file. A root whose manifest has no
    posting pass at all was written before it existed (it was never asked)
    and is `not_read`, not a failure; a pass that was asked and
    not read to the end is `journal_posting_pass_incomplete`, a failure.
    """
    entry = (manifest.get("types") or {}).get(POSTING_PASS_TYPE)
    if not isinstance(entry, dict):
        return {"status": "not_read", "txns": 0, "in_journal": 0,
                "absent": 0}, {}
    slices = entry.get("slices") or {}
    planned = entry.get("planned_slices") or []
    complete = bool(planned) and all(
        isinstance(slices.get(label), dict)
        and slices[label].get("status") == "done" for label in planned)
    posting = set()
    if (entry.get("records") or 0) > 0:
        try:
            for record in store.ndjson_records(POSTING_PASS_TYPE):
                data = record.get("data")
                txn_id = data.get("TxnID") if isinstance(data, dict) else None
                if isinstance(txn_id, str) and txn_id:
                    posting.add(txn_id)
        except (OSError, ValueError):
            complete = False
    absent = sorted(posting - set(journal_txns))
    for txn_id in absent:
        emit("journal_posting_txn_absent", txn_id)
    reasons = {}
    if absent:
        reasons["journal_posting_txn_absent"] = len(absent)
    if not complete:
        reasons["journal_posting_pass_incomplete"] = 1
    return {"status": "read" if complete else "incomplete",
            "txns": len(posting), "in_journal": len(posting) - len(absent),
            "absent": len(absent)}, reasons


def cash_ledger_planned_keys(manifest, store=None):
    """The Cash GeneralLedger keys this code's plan spells over the root's
    own grid (`report_plan.grid`), registry and effective plan both. Empty
    when the root carries no usable grid: with no grid nothing
    of the plan was sent, so no stored slice can be one of its slices.

    The slices are row-sized by the root's OWN records
    (`cash_ledger_month_rows(store)`, the forecast the run planned with), so
    the keys are derived from the same files and agree with the plan that
    sent them; with no store or no records, the fiscal quarters."""
    month_rows = (cash_ledger_month_rows(store, manifest)[0]
                  if store is not None else None)
    grid = (manifest.get("report_plan") or {}).get("grid") or {}
    try:
        calendar_grid = report_requests.FiscalCalendar.from_month_name(
            grid.get("first_month"), int(grid["first_fy"]),
            int(grid["last_fy"]))
    except (KeyError, TypeError, ValueError, report_requests.PlanError):
        return set()
    keys = set()
    for entries in (reports.RUN_PLAN, reports.effective_plan()):
        chosen = [entry for entry in entries
                  if entry.report_type == CASH_LEDGER_REPORT_TYPE]
        if not chosen:
            continue
        try:
            keys.update(planned.key for planned in report_requests.plan(
                calendar_grid, require_verification=False, entries=chosen,
                deduplicate=False, month_rows=month_rows))
        except report_requests.PlanError:
            continue
    return keys


def cash_ledger_planned(entries=None):
    """Whether the plan sends the GeneralLedger at Cash (R2-Cash is owed)."""
    for entry in (entries if entries is not None else reports.RUN_PLAN):
        if entry.report_type == CASH_LEDGER_REPORT_TYPE:
            return "Cash" in (entry.bases or ())
    return False


def cash_trial_balance(ledger, accounts, ambiguous, trial_balance_slices,
                       grid, emit, account_types=None):
    """R2-Cash: per account, the Cash-basis
    GeneralLedger's postings through each TrialBalance slice's end against
    QuickBooks' own TrialBalance at Cash -- the same comparison as R2, on the
    basis no Journal proof covers. A plan that sends the Cash GeneralLedger
    and stored none of it fails (`cash_ledger_no_slices`); a plan that does
    not send it owes nothing and says so."""
    block, ledger_reasons = ledger.section()
    if not (ledger.counts["slices"] - ledger.counts["skipped_basis"]
            - ledger.counts["skipped_unplanned"]):
        if not cash_ledger_planned():
            section = _not_checked("no_cash_ledger_planned")
            section["ledger"] = block
            return section
        ledger_reasons["cash_ledger_no_slices"] = 1
    check = crosscheck.TrialBalanceCheck(accounts, ledger.account_months,
                                         basis="Cash",
                                         account_types=account_types)
    for key, line, payload in trial_balance_slices:
        check.add_slice(key, payload, basis=line.get("basis"),
                        from_date=line.get("from"), to_date=line.get("to"),
                        grid_start=grid.get("from"), emit=emit)
    section = check.result()
    section["accounts"]["ambiguous_names"] = ambiguous
    section["ledger"] = block
    section["reasons"] = section["reasons"] + crosscheck._reason_list(
        ledger_reasons)
    return section


def report_file_of(store, key, line=None):
    """The file that answers a slice: the one its sidecar line names
    (`json.file`: a re-ask of another shape is stored under a shape
    name), else `reports/<key>.json` (a line written before the file name
    was read back). A named file that is not `reports/<safe name>.json` is
    not opened: the sidecar is data, not a path to follow."""
    stored = ((line or {}).get("json") or {}).get("file")
    if isinstance(stored, str) and _REPORT_FILE_RE.match(stored):
        return os.path.join(store.root, *stored.split("/"))
    return store.report_path(key)


def _load_report(store, key, columns=None, line=None):
    """One stored report, or None when it cannot be read.

    None reaches the cross-check as an unreadable slice, which is a reason and
    a failure -- never an empty one. `columns` is the slice line's own count
    of the `IncludeColumn` values its request carried (the sidecar keeps the
    count, not the names). `line` is the slice's sidecar line, which names
    the file that answers it (`report_file_of`).
    """
    try:
        with open(report_file_of(store, key, line), encoding="utf-8") as handle:
            loaded = json.load(handle)
    except (OSError, ValueError):
        return None
    if not isinstance(loaded, dict):
        return None
    # The reading side of `Extractor._checked_payload`: this code never
    # writes a broken map, but a root written before the check existed (or
    # by hand) can hold one, and a cross-check fed one reads every cell under
    # its neighbour's column. Unreadable is the honest answer -- a reason and
    # a failure. Only the STRUCTURE is judged here: a value that does not
    # parse as its column's type in a structurally sound slice is the
    # cross-checks' own `*_unparseable` reason, which fails the run too and
    # says more precisely what is wrong.
    check = crosscheck.payload_column_map(loaded)
    if not crosscheck.column_map_structure_holds(check):
        return None
    # The declared-set rule, in the form the sidecar can carry: a slice sent
    # N columns must declare N + `Blank`. QuickBooks can declare fewer
    # columns than were sent while every colID stays in range -- a
    # structurally sound, mislabelled response that only this count shows.
    # The writing side checks the names themselves.
    if (isinstance(columns, int) and not isinstance(columns, bool)
            and columns > 0 and check.col_desc != columns + 1):
        return None
    return loaded


def crosscheck_failures(manifest):
    """The cross-check reasons that fail a run, recomputed from the sections.

    Like the absence checks, these are read back out of the numbers the
    sections carry rather than trusted as a stored verdict: a hand-edited
    `unverified` key cannot add or remove one. A narrowed extraction is
    exempt for the same reason it is not reconciled.
    """
    reconciliation = manifest.get("reconcile") or {}
    if reconciliation.get("restrictions"):
        return []
    out = []
    for name in ("journal", "trial_balance", "trial_balance_cash"):
        section = reconciliation.get(name)
        if not isinstance(section, dict):
            continue
        for item in section.get("reasons") or []:
            if not isinstance(item, dict):
                continue
            key, count = item.get("reason"), item.get("count")
            if key in crosscheck.FAILURE_REASONS and isinstance(count, int) \
                    and not isinstance(count, bool) and count > 0:
                out.append(key)
    return sorted(set(out))


def reconcile(manifest, spike_result, spike_file=None, store=None):
    """Compare the extraction's per-type record counts with the spike's own.

    The spike counted the same company file independently, so a difference
    here is a real gap and not noise.

    The denominator is whatever the spike result passed in counted, not a
    constant: `spike.COUNT_TARGETS` is derived from `qbxml.QUERY_REGISTRY`,
    so it grows when the registry does. The types with no baseline at all
    are the ones `spike.NOT_COUNTED` names, each with its reason -- that
    table is the authority on this function's blind spots, and this
    docstring deliberately does not repeat the list, because a copy would go
    stale.

    Every type gets an entry: `extracted`, `spike`, `match` (the plain fact),
    `source`, and for a difference the `note` that says why. The one
    difference this comparison cannot judge — a type the spike could not
    count, so there is no baseline at all — is marked `excused`: it is named
    and counted, never dropped, but it does not fail the run. Anything else
    is a mismatch and does, the known-gap types included: the gap list
    excuses an error entry (see error_class), not a missing record, so a type
    the spike *did* count and the extraction came up short on is a real gap.

    An extraction narrowed by --only, --limit or a year window is not
    reconciled at all; see RESTRICTION_ARGUMENTS.

    `store` is the extract root, and with one the two CROSS-checks run here
    too (R2, R3, the posting pass, `cross_checks`): the per-type comparison
    above weighs our counts against the spike's, which come from the same
    family of queries, while those weigh them against QuickBooks' own
    rendered ledger.
    They are attached whatever the per-type comparison decides, because they
    need no baseline -- a run with an unreadable spike result can still be
    told that QuickBooks' Journal names a transaction nobody read.
    """
    reconciliation = {
        "spike_file": spike._file_name(spike_file) if spike_file else None,
        "restrictions": restrictions_of(manifest, spike_result),
        "matched": 0, "total": 0, "mismatched": [], "excused": [], "types": {},
    }
    reconciliation.update(cross_checks(
        manifest, store, restricted=bool(reconciliation["restrictions"])))
    if not isinstance(spike_result, dict):
        reconciliation["summary"] = NO_SPIKE_SUMMARY
        return reconciliation
    if reconciliation["restrictions"]:
        reconciliation["summary"] = PARTIAL_SUMMARY % ", ".join(
            reconciliation["restrictions"])
        return reconciliation
    baseline = spike_baseline(spike_result)
    types = manifest.get("types") or {}
    errored = {error_type(error.get("step"))
               for error in manifest.get("errors") or []
               if isinstance(error, dict)}
    entries, mismatched, excused = {}, [], []
    matched = 0
    raw_counts = spike_result.get("counts")
    raw_counts = raw_counts if isinstance(raw_counts, dict) else {}
    for name, (count, source) in baseline.items():
        entry = types.get(name)
        extracted = entry.get("records") if isinstance(entry, dict) else None
        extracted = extracted if isinstance(extracted, int) else 0
        note = None
        if count is None and count_transport_failed(raw_counts.get(name)):
            # Not "the file has no count for this type" but "the count was
            # never answered": nothing excuses it.
            note = "count_failed"
        elif count is None:
            note = "no_baseline"
        elif entry is None:
            note = "never_attempted"
        elif extracted == count:
            entries[name] = {"extracted": extracted, "spike": count,
                             "match": True, "source": source}
            matched += 1
            continue
        elif name in errored:
            note = "errored"
        elif source == "transactions":
            note = "txn_tally"
        item = {"extracted": extracted, "spike": count, "match": False,
                "source": source if count is not None else None}
        if entry is None:
            item["missing"] = True
        if note is not None:
            item["note"] = NOTES[note]
        if note in EXCUSING_NOTES:
            item["excused"] = True
            excused.append(name)
        else:
            mismatched.append(name)
        entries[name] = item
    reconciliation.update({
        "matched": matched, "total": len(baseline), "mismatched": mismatched,
        "excused": excused, "types": entries,
    })
    reconciliation["summary"] = reconcile_summary(reconciliation)
    return reconciliation


def reconcile_summary(reconciliation):
    """The reconciliation line, as text, for the manifest. Printer.reconcile
    prints the same thing through its own name check."""
    text = "reconcile: %d/%d match, %d MISMATCH" % (
        reconciliation["matched"], reconciliation["total"],
        len(reconciliation["mismatched"]))
    if reconciliation["mismatched"]:
        text += ": " + ", ".join(reconciliation["mismatched"])
    return text + ", %d excused" % len(reconciliation["excused"])


# The two shapes the subcolumn entries send per slice. The names are
# labels of our own request, never anything read out of a response.
REPORT_VARIANTS = ("plain", "subcolumns")
# A report TYPE name, which is not a record type name: `1099Detail` is a real
# `GeneralDetailReportType` value, so the leading character may be a digit.
# Filtering report types with `_SPIKE_TYPE_RE` would have dropped that whole
# type out of the aggregates -- silently, which is the one failure mode this
# phase may not have.
_REPORT_TYPE_RE = re.compile(r"\A[A-Za-z0-9][A-Za-z0-9]{0,39}\Z")


def subcolumn_comparison(slices):
    """Per type: did `IncludeSubcolumns` change the number of columns?

    This is the one question no schema can answer -- whether QuickBooks
    returns the comparison subcolumns WITHOUT the child -- and the run answers
    it for free, because the subcolumn entries send both shapes over the same
    periods.
    Two sidecar lines of one type that share scheme, label and basis and
    differ only in the variant are a pair, and `ColDesc` counts are what is
    compared: a structural count, so the answer needs no record content to be
    readable, and it is recoverable from the sidecar afterwards without
    re-running one request.

    `same` is True when every pair agreed, False when any pair differed, and
    None when there was no pair to compare (no `done` response on one of the
    two shapes).
    """
    shapes = collections.defaultdict(dict)
    for entry in slices:
        if entry.get("status") != "done":
            continue
        variant = entry.get("variant")
        count = entry.get("col_desc")
        if variant not in REPORT_VARIANTS or not isinstance(count, int):
            continue
        shapes[(entry.get("type"), entry.get("scheme"), entry.get("label"),
                entry.get("basis"))][variant] = count
    out = {}
    for (name, _scheme, _label, _basis), counts in shapes.items():
        if not isinstance(name, str) or not _REPORT_TYPE_RE.match(name):
            continue
        item = out.setdefault(name, {"plain": set(), "subcolumns": set(),
                                     "pairs": 0, "same": None})
        for variant in REPORT_VARIANTS:
            if variant in counts:
                item[variant].add(counts[variant])
        if len(counts) == len(REPORT_VARIANTS):
            item["pairs"] += 1
            agreed = counts["plain"] == counts["subcolumns"]
            item["same"] = agreed if item["same"] is None else (
                item["same"] and agreed)
    return {name: {"plain": sorted(item["plain"]),
                   "subcolumns": sorted(item["subcolumns"]),
                   "pairs": item["pairs"], "same": item["same"]}
            for name, item in out.items()}


def report_aggregates(slices, planned=None, probe=None, learned=None):
    """{report type: aggregate} over the report sidecar's own lines.

    The manifest carries one entry per report type where the plan has
    thousands of slices, and they are RECOMPUTED from the sidecar on every
    write rather than accumulated beside it -- which is what makes a manifest
    that lags the sidecar by up to `REPORT_MANIFEST_EVERY` slices harmless: the
    next write derives the whole aggregate from the evidence again.

    `planned` is {type: planned slices} and `probe` {type: ProbeResult-like
    dict}; both are what the run knows and the sidecar does not. `learned`
    is the root's `LearnedRefusals`, read from its own
    `report-learned.ndjson`: it is what tells a refusal the run already
    corrected from one that still stands (`our_request_refused`).
    """
    learned = learned if learned is not None else LearnedRefusals()
    out = {}
    columns = subcolumn_comparison(slices)
    # The per-slice `columns` count, per type, as the sidecar recorded it:
    # the only evidence that a slice really carried the column set the
    # manifest reports for its type.
    recorded_columns = collections.defaultdict(collections.Counter)

    def entry_for(name):
        plan_entry = reports.REGISTRY_BY_TYPE.get(name)
        return out.setdefault(name, {
            "request": plan_entry.request if plan_entry else None,
            "enumeration": plan_entry.enumeration if plan_entry else None,
            "planned": int((planned or {}).get(name, 0)),
            "recorded": 0, "rows": 0, "seconds": 0.0, "sub_slices": 0,
            "statuses": {}, "status_codes": {},
            # Period children of a point-in-time slice (an older split),
            # counted here and NOWHERE else -- not in `recorded`,
            # `statuses`, `rows` or `sub_slices` -- because they are not the
            # parent's answer; and the point-in-time parents still standing
            # `split`, i.e. never answered (`position_split_unanswered`).
            "superseded_sub_slices": 0, "position_splits": 0,
            # What the run learned for this type, as `child=value`, and
            # how many of its slices are still refused for a reason that is
            # ours (`refusal_kind`) and that no lesson answered, and how
            # many with a code nobody has classified. These two are what
            # `OUR_REFUSAL_REASON` and `UNCLASSIFIED_REFUSAL_REASON` are
            # recomputed from.
            "learned": learned.type_lessons(name),
            "our_request_refused": 0, "unclassified_refused": 0,
            "documented_refused": 0,
        })

    for entry in slices:
        name = entry.get("type")
        if not isinstance(name, str) or not _REPORT_TYPE_RE.match(name):
            continue
        item = entry_for(name)
        if superseded_sub_slice(entry):
            item["superseded_sub_slices"] += 1
            continue
        if _position_split(entry):
            item["position_splits"] += 1
        item["recorded"] += 1
        status = report_status(entry.get("status"))
        item["statuses"][status] = item["statuses"].get(status, 0) + 1
        code = entry.get("statusCode")
        if isinstance(code, int) and not isinstance(code, bool):
            key = str(code)
            item["status_codes"][key] = item["status_codes"].get(key, 0) + 1
        if status == _REFUSED_STATUS:
            kind = refusal_kind(code, name, entry.get("sent"))
            if kind == "ours" and not learned.resolves(entry):
                item["our_request_refused"] += 1
            elif kind == "unclassified":
                item["unclassified_refused"] += 1
            elif kind == "documented":
                item["documented_refused"] += 1
        if isinstance(entry.get("rows"), int):
            item["rows"] += entry["rows"]
        if isinstance(entry.get("seconds"), (int, float)):
            item["seconds"] = round(item["seconds"] + entry["seconds"], 3)
        if entry.get("split_of"):
            item["sub_slices"] += 1
        count = entry.get("columns")
        # A `split` parent holds no data -- its children carry it, each
        # counted here on its own line -- and it is never re-asked whole
        # (`ReportPhase.recorded`), so its count would keep a type
        # "changed" after every child was re-asked with the new set.
        if (isinstance(count, int) and not isinstance(count, bool)
                and status != _SPLIT_STATUS):
            recorded_columns[name][count] += 1
    for name in set(planned or ()) | set(probe or ()):
        entry_for(name)
    for name, measured in (probe or {}).items():
        item = out[name]
        item["accepted_columns"] = list(measured.get("accepted_columns") or ())
        item["columns"] = measured.get("columns")
        item["columns_bounded"] = measured.get("bounded")
        item["columns_independent"] = measured.get("independent")
        item["probe_requests"] = measured.get("requests")
        # QuickBooks' own words about this type, kept because they are the
        # only diagnosis there is: which codes it refused the probe with,
        # which candidate columns it named invalid, and which element it
        # named that is NOT a column -- the last one is a per-type child
        # refusal, i.e. exactly what `gen_child_validity.py` has to infer by
        # difference when nobody recorded it.
        item["refused_codes"] = list(measured.get("refused_codes") or ())
        item["refused_columns"] = list(measured.get("refused_columns") or ())
        item["refused_elements"] = list(
            measured.get("refused_elements") or ())
        # ... and the message beside each code: a 3262 names no element, so
        # without the message the whole diagnosis would be a bare number.
        item["refused_messages"] = list(
            measured.get("refused_messages") or ())
        # Which documented-restricted columns were never asked for, and why.
        item["excluded_columns"] = list(
            measured.get("excluded_columns") or ())
        item["excluded_reason"] = measured.get("excluded_reason")
        # The code of a whole-type refusal that is the company file's
        # own state, or None. Not an unfinished measurement.
        item["columns_feature_gap"] = measured.get("feature_gap")
        # The column map's verdict and which columns it cost, by name
        # and reason -- no silent narrowing.
        item["columns_integrity"] = measured.get("integrity")
        item["columns_value_checked"] = measured.get("value_checked")
        item["columns_broken"] = list(measured.get("broken_columns") or ())
        item["probe_period"] = list(measured.get("probe_period") or ())
        item["confirmation_period"] = list(
            measured.get("confirmation_period") or ())
        item["columns_confirmed"] = measured.get("confirmed")
        item["columns_required_broken"] = list(
            measured.get("required_broken") or ())
        item["probe_trace"] = [dict(entry) for entry in
                               measured.get("trace") or ()]
        item["columns_not_offered"] = list(measured.get("not_offered") or ())
        item["columns_empties_report"] = list(
            measured.get("empties_report") or ())
        # Where a reused set came from (`record`, `manifest`; None =
        # measured by this invocation) and how a re-probe of it failed while
        # the recorded set stood (`failed`, `bounded`, `not_independent`,
        # `converged_empty`, `required_broken`; None: no such re-probe).
        item["columns_reused"] = measured.get("reused")
        item["columns_reprobe_failed"] = measured.get("reprobe_failed") or None
        # How many RECORDED slices of this type carried a different column
        # set than the one this invocation uses. It is the resume's
        # signal: a set measured again under other conditions (a
        # finished set is otherwise reused, not re-probed) plus a kill
        # leaves earlier slices with fewer (or more) columns than
        # `accepted_columns` claims for the type. Such a line reads as NOT
        # recorded (`ReportPhase.recorded`) and the slice is asked again with
        # this invocation's set, so the count is non-zero at the end only where
        # a re-ask did not happen or did not finish (the cap, a kill, a session
        # that ended) -- and the next `--reports-only` / `--resume` re-asks
        # exactly those. One exception inside one invocation: a type whose
        # probe failed with no finished set to fall back on keeps the `done`
        # lines an earlier invocation answered with a measured set
        # (`ReportPhase.fallback_types`), and those count here.
        expected = len(measured.get("accepted_columns") or ())
        item["columns_mismatched"] = sum(
            count for value, count in recorded_columns.get(name, {}).items()
            if value != expected)
    for name, item in out.items():
        if name in columns:
            item["col_desc"] = columns[name]
    return out


def report_status_counts(reports=None, report_types=None):
    """{status: count} over every report entry a manifest carries.

    Both shapes at once, and that is deliberate: the ten-report path writes
    one entry per report under `reports`, while the plan writes one aggregate
    per report TYPE under `report_types` with its slices counted per status.
    The summary line claims to account for every report entry, so it has to add
    up both.
    """
    counts = {status: 0 for status in REPORT_STATUSES}
    for entry in (reports or {}).values():
        if isinstance(entry, dict) and entry.get("status") in counts:
            counts[entry["status"]] += 1
    for entry in (report_types or {}).values():
        if not isinstance(entry, dict):
            continue
        for status, count in (entry.get("statuses") or {}).items():
            if status in counts and isinstance(count, int) \
                    and not isinstance(count, bool):
                counts[status] += count
    return counts


def classify_errors(errors, reports=None, report_types=None):
    """{"known_gap": n, "unexpected": n, "refused_reports": n,
    "skipped_reports": n, "errored_reports": n, "split_reports": n}.

    A report QuickBooks refuses is counted here but is not an error entry:
    its status code and redacted message live in the report's own manifest
    entry, and whether it fails the run depends on its code's class (see
    unverified_claims: ours fails, the file's state does not). A report that
    broke the session instead of being refused *is* an
    error entry, and an unexpected one.

    A report nobody asked for is counted too: otherwise a run whose every
    report was `skipped` would be counted in no class at all, and the summary
    line would say "0 refused reports" while every report of the plan had
    never been sent. A report that broke the session is counted as well
    (`errored_reports`). Those three plus the `done` ones account
    for every entry in `reports` -- the property is checked, not claimed:
    see REPORT_CLASSES.
    """
    classes = {name: 0 for name in ERROR_CLASSES}
    for error in errors or []:
        if not isinstance(error, dict):
            continue
        name = error.get("class")
        if name not in classes:
            name = error_class(error.get("step"), error.get("statusCode"))
        classes[name] += 1
    counts = report_status_counts(reports, report_types)
    for status, key in REPORT_CLASSES.items():
        classes[key] = counts[status]
    return classes


def unmeasured_column_types(manifest):
    """The report types whose accepted column set was not measured to the end.

    Recomputed from `report_plan.probe`'s own lists, never trusted as a
    stored verdict. Only names that look like a report type
    are kept, so a hand-edited manifest cannot push free text onto the line
    this feeds.
    """
    probe = ((manifest.get("report_plan") or {}).get("probe") or {})
    names = set()
    for key in UNMEASURED_COLUMN_KEYS:
        for name in probe.get(key) or ():
            if isinstance(name, str) and _PRINT_TYPE_RE.match(name):
                names.add(name)
    return sorted(names)


def columns_all_empty(manifest):
    """True when EVERY probed report type's accepted column set was empty.

    Recomputed from `report_plan.probe`'s own two numbers -- how many types
    the probe covers and which of them came back with no column -- never
    from a stored verdict. A manifest with no probe block
    (a `--only` run, a root written before the plan existed) claims nothing.

    The condition is deliberately "all of them" and not "most": one type
    that accepts no column is a measured fact about that type (the two aging
    summaries accept no column and are left out of the probe, per Intuit's
    Table 9-11), while all of them is a statement about the probe.
    """
    probe = ((manifest.get("report_plan") or {}).get("probe") or {})
    types = probe.get("types")
    if not isinstance(types, int) or isinstance(types, bool) or types <= 0:
        return False
    empty = {name for name in probe.get("empty") or ()
             if isinstance(name, str) and _PRINT_TYPE_RE.match(name)}
    return len(empty) >= types


def columns_changed_types(manifest):
    """Report types whose stored slices do not all carry this run's accepted
    column set.

    Recomputed from `report_types.<Type>.columns_mismatched`, which
    `report_aggregates()` derives from the sidecar's own per-slice `columns`
    counts -- so the claim rests on the evidence, not on a stored verdict.
    Only names that look like a report type are kept, so a
    hand-edited manifest cannot push free text onto the line this feeds.
    """
    names = set()
    for name, item in (manifest.get("report_types") or {}).items():
        if not isinstance(item, dict) or not isinstance(name, str):
            continue
        count = item.get("columns_mismatched")
        if (isinstance(count, int) and not isinstance(count, bool)
                and count > 0 and _PRINT_TYPE_RE.match(name)):
            names.add(name)
    return sorted(names)


def position_split_types(manifest):
    """Report types with a point-in-time slice still standing `split`,
    from `report_types.<Type>.position_splits`, which `report_aggregates()`
    recomputes from the sidecar on every manifest write."""
    names = set()
    for name, item in (manifest.get("report_types") or {}).items():
        if not isinstance(item, dict) or not isinstance(name, str):
            continue
        count = item.get("position_splits")
        if (isinstance(count, int) and not isinstance(count, bool)
                and count > 0 and _PRINT_TYPE_RE.match(name)):
            names.add(name)
    return sorted(names)


UNNAMED_COLUMN_REFUSAL_CODE = "1000"


def unnamed_refusal_types(manifest):
    """The report types with a slice answered status 1000 while a column set
    went with it: QuickBooks names no element in a 1000, so the probe
    could not learn which column it refused, and a probe month with no row
    never sees it. Each is a probe gap when the same request answers without
    `IncludeColumn`: the slice is already a `refused_unclassified` entry
    naming the type and the code, and this names the likely cause. Read from
    `report_types.<Type>` (`status_codes`, `columns`), never from the
    manifest's free text."""
    names = set()
    for name, item in (manifest.get("report_types") or {}).items():
        if not isinstance(item, dict) or not isinstance(name, str):
            continue
        codes = item.get("status_codes")
        count = (codes.get(UNNAMED_COLUMN_REFUSAL_CODE)
                 if isinstance(codes, dict) else None)
        columns = item.get("columns")
        if (isinstance(count, int) and not isinstance(count, bool)
                and count > 0 and isinstance(columns, int)
                and not isinstance(columns, bool) and columns > 0
                and _PRINT_TYPE_RE.match(name)):
            names.add(name)
    return sorted(names)


def our_refusal_types(manifest, kind="ours"):
    """The report types with a slice still REFUSED for a reason of ours.

    Two sources, both the manifest's own: `report_types.<Type>.
    our_request_refused` (recomputed from the sidecar by
    `report_aggregates`, minus every refusal a lesson of this root answered)
    and the ten basic reports' entries, whose refusals carry their code. A
    refusal's kind is its code's class (`refusal_kind`); `kind` is "ours"
    or "unclassified". Names that do not look like a report type are
    dropped, so a hand-edited manifest cannot push text onto the line."""
    field = {"ours": "our_request_refused",
             "unclassified": "unclassified_refused",
             "documented": "documented_refused"}[kind]
    names = set()
    for name, item in (manifest.get("report_types") or {}).items():
        if not isinstance(item, dict) or not isinstance(name, str):
            continue
        count = item.get(field)
        if (isinstance(count, int) and not isinstance(count, bool)
                and count > 0 and _PRINT_TYPE_RE.match(name)):
            names.add(name)
    for entry in (manifest.get("reports") or {}).values():
        if not isinstance(entry, dict) or entry.get("status") != "refused":
            continue
        name = entry.get("type")
        if (isinstance(name, str) and _PRINT_TYPE_RE.match(name)
                and refusal_kind(entry.get("statusCode")) == kind):
            names.add(name)
    return sorted(names)


def run_child_validity(coverage, manifest):
    """The coverage with THIS run's own statuses folded in: a type with at
    least one `done` slice in this root
    (`report_types.<Type>.statuses`, recomputed from the sidecar) is not
    "refused in every shape planned", whatever the vendored table measured
    on another root. Used for the end-of-run line only."""
    answered = {name for name, item in
                (manifest.get("report_types") or {}).items()
                if isinstance(item, dict)
                and isinstance(item.get("statuses"), dict)
                and (item["statuses"].get("done") or 0) > 0}
    out = dict(coverage)
    out["types_refused_whole_shape"] = [
        name for name in coverage.get("types_refused_whole_shape") or ()
        if name not in answered]
    return out


def records_without_content(manifest):
    """{type: empty records} from `types.<Type>.records_empty`.

    Recomputed from the manifest's per-type counts, which the record phase
    derives from each done slice's own count -- never a stored verdict."""
    out = {}
    for name, entry in (manifest.get("types") or {}).items():
        count = entry.get("records_empty") if isinstance(entry, dict) else 0
        if (isinstance(count, int) and not isinstance(count, bool)
                and count > 0 and isinstance(name, str)
                and _PRINT_TYPE_RE.match(name)):
            out[name] = count
    return dict(sorted(out.items()))


def empty_shell_proof(manifest):
    """{type: proof} for every type in `records_without_content`.

    QuickBooks returns every `PaycheckRet` and `PayrollLiabilityCheckRet` of
    the Rock Castle sample as an empty shell (status 0; no request shape
    returns their content), while the same run
    read those transactions' lines in TransactionQuery's rows and R3
    matched every one in the Journal. A type is `proven_elsewhere` only
    when BOTH hold:

      (a) every record of the type is an empty shell
          (`records == records_empty`), and
      (b) every one of its TxnIDs is in the TransactionQuery rows AND was
          matched in the Journal: the rows' TxnIDs of that TxnType number
          exactly the shells (`in_transaction_rows == records`) and every
          one of them was named by the Journal (`in_journal` equal).

    Any shortfall -- a partly empty type, a TxnID missing from either
    source, R3 not run (a narrowed run, no root, no Journal slice) -- is
    `proven_elsewhere: False` with `why` naming it. Recomputed from the
    manifest's own counts every time, never from a stored verdict: a
    hand-edited `records_without_content` key adds and removes nothing.
    Counts and keys only, never a TxnID."""
    types = manifest.get("types") or {}
    reconcile_block = manifest.get("reconcile") or {}
    journal = reconcile_block.get("journal")
    journal = journal if isinstance(journal, dict) else {}
    checked = (journal.get("checked") is True
               and not reconcile_block.get("restrictions"))
    rows = journal.get("extracted_from_transaction_rows")
    rows = rows if isinstance(rows, dict) else {}
    by_type = {item.get("type"): item
               for item in journal.get("by_record_type") or []
               if isinstance(item, dict)}

    def count(value):
        return (value if isinstance(value, int)
                and not isinstance(value, bool) and value >= 0 else 0)

    out = {}
    for name, empty in records_without_content(manifest).items():
        records = count((types.get(name) or {}).get("records"))
        in_rows = count(rows.get(name))
        seen = by_type.get(name) or {}
        in_journal = count(seen.get("in_journal"))
        if records != empty:
            why = "partly_empty"
        elif not checked:
            why = "journal_not_run"
        elif in_rows != records:
            why = "txn_rows_short"
        elif count(seen.get("txns")) != in_rows or in_journal != in_rows:
            why = "not_in_journal"
        else:
            why = None
        out[name] = {"records": records, "empty": empty,
                     "in_transaction_rows": in_rows,
                     "in_journal": in_journal,
                     "proven_elsewhere": why is None}
        if why:
            out[name]["why"] = why
    return out


def empty_content_unproven(manifest):
    """{type: why} for the `records_without_content` types NOT proven read
    elsewhere -- the ones that fail the run."""
    return {name: proof["why"]
            for name, proof in empty_shell_proof(manifest).items()
            if not proof["proven_elsewhere"]}


# Which records say a report type HAS rows in a slice's window.
#
#   records_changed  a transaction record was created or modified in it
#                    (`TimeCreated` / `TimeModified`): QuickBooks' audit trail
#                    is filtered on exactly that (the same fields
#                    `record_event_span` lays its grid on). The one gated
#                    basis.
#   records_dated    any transaction dated in it. No table says which of them
#                    the report renders (a Cash ledger leaves out the unpaid
#                    ones, a 1099 detail all but the mapped accounts', the
#                    inventory detail all but the inventory lines'), so an
#                    empty slice here is a FINDING: counted and printed, it
#                    fails nothing.
#
# The Journal is `records_dated` too. A basis built from R3's own matches
# ("types wholly in the Journal") is circular: a Journal month answered empty
# drops its transactions out of the Journal, so their type is no longer "wholly
# in" it and the month is no longer judged. The Journal's real guard is the
# posting pass's `posting_pass_check`: QuickBooks' own TransactionQuery names
# every posting transaction, and one no Journal slice holds fails the run as
# `journal_posting_txn_absent`.
EMPTINESS_CHANGED = "records_changed"
EMPTINESS_DATED = "records_dated"
EMPTINESS_BASES = (EMPTINESS_CHANGED, EMPTINESS_DATED)
EMPTINESS_GATED_BASES = frozenset({EMPTINESS_CHANGED})
# The report types with a derivation of their own; every other DETAIL type
# whose slices are periods (not an as-of position) is `records_dated`.
EMPTINESS_TYPE_BASIS = {"AuditTrail": EMPTINESS_CHANGED}
_EMPTINESS_DETAIL_SUFFIX = "DetailReportType"
# Schemes whose slice is a position at a date, not the activity of a period.
_EMPTINESS_POSITION_SCHEMES = frozenset({"as_of_fy_end"})


def record_event_days(store):
    """({txn type: sorted TxnDate days}, sorted TimeCreated/TimeModified
    days), read from the run's own transaction NDJSON.

    Dates only -- nothing else of a record is kept. A record contributes
    both its creation and its modification day, because each is an audit
    trail entry. A type with no NDJSON (or a torn one) contributes nothing,
    `record_event_span`'s rule.

    UNMEASURED ASSUMPTION: every one of the `txn_bearing_types()` --
    TimeTracking, VehicleMileage and the five payroll transactions included
    -- appears in QuickBooks' Audit Trail. Which transaction types the
    report lists has not been measured. On a company file where a month's
    only change is such a type, the run would fail if the Audit Trail leaves
    it out; narrow this set only once a live Audit Trail answer shows which
    types it holds."""
    dated, changed = {}, []
    for name in txn_bearing_types():
        days, events = [], []
        try:
            for record in store.ndjson_records(name):
                data = record.get("data") if isinstance(record, dict) else None
                if not isinstance(data, dict):
                    continue
                for field, sink in (("TxnDate", days),
                                    ("TimeCreated", events),
                                    ("TimeModified", events)):
                    value = data.get(field)
                    if isinstance(value, str) and _DATE_RE.match(value[:10]):
                        sink.append(value[:10])
        except (OSError, ValueError):
            continue
        if days:
            dated[name] = sorted(days)
        changed.extend(events)
    return dated, sorted(changed)


def _days_in(days, start, end):
    """How many of the sorted `days` fall in [start, end]; an open end is
    unbounded on that side."""
    low = bisect.bisect_left(days, start) if start else 0
    high = bisect.bisect_right(days, end) if end else len(days)
    return max(high - low, 0)


def slice_data_rows(store, line):
    """The `DataRow` count of one sidecar line: its own `data_rows`, else --
    a line written before `data_rows` was recorded -- counted from the stored
    response it names
    (`crosscheck.payload_column_map`). None when neither can be read."""
    count = line.get("data_rows")
    if isinstance(count, int) and not isinstance(count, bool) and count >= 0:
        return count
    stored = (line.get("json") or {}).get("file")
    if not isinstance(stored, str) or not stored:
        return None
    try:
        with open(os.path.join(store.root, stored), encoding="utf-8") as h:
            payload = json.load(h)
    except (OSError, ValueError):
        return None
    if payload is not None and not isinstance(payload, dict):
        return None
    return crosscheck.payload_column_map(payload).data_rows


def report_emptiness(store, manifest, slices=None):
    """{report type: counts} -- the `done` slices with NO data row, and how
    many of them the run's own records say should have had rows.

    A report can answer `done` with only its TotalRow (QuickBooks has been
    seen to answer every AuditTrail slice that way) while the company's
    transactions carry `TimeModified` in nearly every month; without this
    comparison of a report's emptiness with the records the run would exit
    0. The basis per type is `EMPTINESS_TYPE_BASIS` (else
    `records_dated` for a period-sliced detail type; summaries, agings and
    positions are not judged). Recomputed from the sidecar's latest line per
    key and the NDJSON on every call -- never from a stored verdict. `gated` is
    True where an expected-but-empty slice fails the run. Counts and keys
    only."""
    if slices is None:
        slices = store.load_report_sidecar()
    lines = [line for line in slices.values()
             if isinstance(line, dict) and line.get("status") == "done"
             and isinstance(line.get("type"), str)
             and _PRINT_TYPE_RE.match(line["type"])]
    if not lines:
        return {}
    dated, changed = record_event_days(store)
    all_dated = sorted(day for days in dated.values() for day in days)
    out = {}
    for line in lines:
        name = line["type"]
        basis = EMPTINESS_TYPE_BASIS.get(name)
        if basis is None:
            enumeration = line.get("enumeration")
            if (not isinstance(enumeration, str)
                    or not enumeration.endswith(_EMPTINESS_DETAIL_SUFFIX)
                    or line.get("scheme") in _EMPTINESS_POSITION_SCHEMES
                    or line.get("scheme") == reports.UNDATED):
                continue
            basis = EMPTINESS_DATED
        days = {EMPTINESS_CHANGED: changed,
                EMPTINESS_DATED: all_dated}[basis]
        item = out.setdefault(name, {
            "basis": basis, "slices": 0, "empty": 0, "expected_empty": 0,
            "unknown": 0, "unknown_expected": 0,
            "gated": basis in EMPTINESS_GATED_BASES})
        item["slices"] += 1
        start, end = line.get("from"), line.get("to")
        owed = _days_in(days, start if isinstance(start, str) else None,
                        end if isinstance(end, str) else None) > 0
        rows = slice_data_rows(store, line)
        if rows is None:
            # Uncounted is not verified; one that owed rows is named
            # apart (`report_rows_uncountable_where_records_exist`).
            item["unknown"] += 1
            if owed:
                item["unknown_expected"] += 1
            continue
        if rows > 0:
            continue
        item["empty"] += 1
        if owed:
            item["expected_empty"] += 1
    return dict(sorted(out.items()))


def report_filter_checks(slices):
    """{event-dated type: {checked, other_window, unreadable}} over the
    sidecar's latest `done` line per key: how many answers of the
    modified-date axis named the window asked. Recomputed on every finish
    from the stored lines, never from a stored verdict. A line
    with no `window_check` (written before it existed, or not an event-dated
    type) is not judged. Counts and type names only."""
    out = {}
    for line in slices.values():
        if (not isinstance(line, dict) or line.get("status") != "done"
                or line.get("date_axis") != reports.DATE_AXIS_MODIFIED
                or not isinstance(line.get("type"), str)
                or not _PRINT_TYPE_RE.match(line["type"])):
            continue
        verdict = line.get("window_check")
        if verdict not in (report_requests.WINDOW_OK,
                           report_requests.WINDOW_OTHER,
                           report_requests.WINDOW_UNREADABLE):
            continue
        item = out.setdefault(line["type"], {
            "checked": 0, "other_window": 0, "unreadable": 0})
        item["checked"] += 1
        if verdict == report_requests.WINDOW_OTHER:
            item["other_window"] += 1
        elif verdict == report_requests.WINDOW_UNREADABLE:
            item["unreadable"] += 1
    return dict(sorted(out.items()))


def report_filter_types(manifest, field="other_window"):
    """{type: slices} the run fails on for `field` ("other_window" or
    "unreadable"), read off the stored block with the type name and the count
    re-checked, so a hand-edited block cannot invent a type."""
    out = {}
    for name, item in (manifest.get("report_filter") or {}).items():
        if (not isinstance(item, dict) or not isinstance(name, str)
                or not _PRINT_TYPE_RE.match(name)
                or name not in reports.MODIFIED_DATE_TYPES):
            continue
        count = item.get(field)
        if (isinstance(count, int) and not isinstance(count, bool)
                and count > 0):
            out[name] = count
    return out


def report_empty_types(manifest, field="expected_empty"):
    """{type: slices} the run fails on: a gated basis with an
    expected-but-empty slice (`field` "expected_empty") or an
    expected-but-uncountable one ("unknown_expected").
    Read off the basis KEY against `EMPTINESS_GATED_BASES`, not off the
    stored `gated` flag."""
    out = {}
    for name, item in (manifest.get("report_emptiness") or {}).items():
        if not isinstance(item, dict) or not isinstance(name, str):
            continue
        count = item.get(field)
        if (isinstance(count, int) and not isinstance(count, bool)
                and count > 0 and item.get("basis") in EMPTINESS_GATED_BASES
                and _PRINT_TYPE_RE.match(name)):
            out[name] = count
    return out


def child_validity_violations():
    """The (type, child) pairs the plan sends that QuickBooks refused.

    Computed from `reports.effective_plan()` and the measured table, not from
    a manifest: both are in this process, and the question -- does what we
    are about to send contradict what we measured? -- is about the code, not
    about one run's bookkeeping. It must always be empty; it is a list rather
    than a boolean because the operator's next step is to read which pair.
    """
    return reports.child_validity_coverage()["refused_planned"]


def in_flight_unverified(manifest, stored=()):
    """The claims a run has already broken, for a PARTIAL manifest.

    `unverified_claims()` is the verdict and runs once, in `finish()`, so a
    manifest written mid-run (`REPORT_MANIFEST_EVERY` = 50 slices) carried
    only the reasons the run had explicitly STORED -- the fiscal-year verdict
    and nothing else. Without more, a partial manifest could read
    `unverified: []` while report types were already recorded `bounded` and
    holding an empty accepted column set: the signal is not missing, it has
    not been computed yet. `unverified_claims()` recomputed over such a
    manifest answers `['columns_unmeasured', 'nothing_reconciled']` and
    `exit_code()` answers 1, so nothing can reach exit 0 -- but an operator
    watching the file for hours would not see it, and the partial manifest
    is the only thing an unattended run shows while it runs.

    Only the reasons that are already DECIDED are added here. The probe runs
    before the plan's first slice, so `columns_unmeasured` is final by the
    time any mid-run write happens, and the cap is a fact the moment it is
    reached. `nothing_reconciled`, `every_report_skipped` and
    `empty_report_plan` are deliberately NOT: they are true of every
    unfinished run and would make a progress file cry wolf.
    """
    reasons = list(stored)
    for present, reason in (
            (unmeasured_column_types(manifest), COLUMNS_UNMEASURED_REASON),
            (columns_changed_types(manifest), COLUMNS_CHANGED_REASON),
            # Decided as soon as the probe has covered every type, which is
            # before the plan's first slice -- so it belongs on the progress
            # file an unattended run shows while it runs. `columns_all_empty`
            # is False while the probe is still running (fewer `empty`
            # entries than types), so it cannot cry wolf.
            (columns_all_empty(manifest), COLUMNS_ALL_EMPTY_REASON)):
        if present and reason not in reasons:
            reasons.append(reason)
    phase = manifest.get("report_plan") or {}
    sent, cap = phase.get("sent"), phase.get("max_requests")
    if (isinstance(sent, int) and isinstance(cap, int)
            and not isinstance(sent, bool) and sent >= cap > 0
            and REQUEST_CAP_REASON not in reasons):
        reasons.append(REQUEST_CAP_REASON)
    return reasons


def unverified_claims(manifest):
    """The completeness checks an unrestricted run owes and did not make.

    A full run -- no `--only`, no `--limit`, no narrowing year window -- is a
    completeness claim, and the only thing it leaves an unattended operator
    is its exit code. Two facts alone, an unexpected error entry and a count
    mismatch, would both be **complaints**, so a run that made no comparison
    at all would raise neither: a run whose baseline was missing or
    unreadable (a mistyped `--spike`, a deleted results file) reconciles
    nothing and, with no period to derive, records every report `skipped` --
    and would exit 0 having extracted the records and checked none of them,
    saying so in one stdout line nobody reads at 04:00.

    So the two halves of the cross-check have to be *present*, not merely
    free of complaints:
      * `nothing_reconciled` -- not one type was compared with a baseline;
      * `every_report_skipped` -- not one report was asked for.

    A **restricted** run is exempt, because it never claimed completeness and
    `reconcile()` deliberately does not judge it (RESTRICTION_ARGUMENTS); a
    genuinely absent baseline there stays the warning it was. The flags come
    out of the manifest's own `arguments`, so a `--reports-only` run is
    judged by the extraction it describes.

    **A refusal fails the run when it is ours, and only then.** Not every
    refusal is the company file's state: 3262 is QuickBooks' own status code
    for a report this company file cannot produce (a payroll report without
    the subscription), but `reports.REFUSAL_CODE_CLASSES` reads each code
    off the message QuickBooks returns with it, and 3151 / 3152 / 3150 are
    statements about the request WE built. So the distinction is drawn by
    that table, not by "who answered":

      * `feature_gap` (3250, 3262): the company file's own state. Recorded
        per entry with its code, counted on the summary line, and it fails
        nothing -- failing it would paint the file permanently red for a fact
        about Intuit's product, the surest way to teach an operator to ignore
        an exit code;
      * `our_request` / `missing_required` (3151, 3152, 3150): a defect of
        ours. The run first corrects what QuickBooks NAMED
        (`LearnedRefusals`); a slice still refused at the end is
        `refused_by_our_request`, by type;
      * a code the table does not classify: `refused_unclassified`. Calling
        an unread code the file's state would be a predicted status code,
        which this tool never makes; it is the record side's rule, where a
        status that is not a measured `KNOWN_GAPS` pair is `unexpected`.

    Both are recomputed from the per-type aggregates, which
    `report_aggregates()` recomputes from the sidecar and the root's lessons
    on every manifest write, never trusted as a stored key. A skip is still
    *our own* non-answer and is counted apart.
    """
    # A reason the run recorded and this function cannot recompute comes
    # first, and it survives the restriction exemption below: a wrong
    # fiscal-year convention is not an incomplete claim, it is a wrong one,
    # and a narrowed run that asked the wrong period asked the wrong
    # question too.
    stored = [reason for reason in (manifest.get("unverified") or [])
              if reason in STORED_UNVERIFIED_REASONS]
    # The request cap, recomputed rather than trusted: the report phase stops
    # at --max-requests, so a counter that reached the cap IS the claim, and a
    # hand-edited `unverified` key cannot add or remove it. Like the
    # fiscal-year reason it survives the restriction exemption below -- a run
    # that stopped early asked an incomplete question either way.
    phase = manifest.get("report_plan") or {}
    sent, cap = phase.get("sent"), phase.get("max_requests")
    if (isinstance(sent, int) and isinstance(cap, int)
            and not isinstance(sent, bool) and sent >= cap > 0
            and REQUEST_CAP_REASON not in stored):
        stored.append(REQUEST_CAP_REASON)
    # The unfinished measurement, recomputed from the probe's own lists.
    # It survives the restriction exemption for the cap's reason: a type read
    # with fewer columns than QuickBooks would accept answered a NARROWER
    # question, whether or not the run claimed completeness -- and the columns
    # it did not ask for (`Memo`, `SplitAccount`, `Quantity`, `Class`) are
    # content no later run of this company file can recover.
    if (unmeasured_column_types(manifest)
            and COLUMNS_UNMEASURED_REASON not in stored):
        stored.append(COLUMNS_UNMEASURED_REASON)
    # The same for a changed column set, with the same exemption-survival: a
    # stored slice that asked for another column set is content this run
    # cannot describe, narrowed or not.
    if (columns_changed_types(manifest)
            and COLUMNS_CHANGED_REASON not in stored):
        stored.append(COLUMNS_CHANGED_REASON)
    # The whole-plan probe failure. It survives the restriction
    # exemption for the same reason as the two above: a narrowed run whose
    # every report went out with no IncludeColumn child read QuickBooks'
    # default layout instead of the columns the plan is about, and on a
    # company file we cannot re-read those columns are gone either way.
    if (columns_all_empty(manifest)
            and COLUMNS_ALL_EMPTY_REASON not in stored):
        stored.append(COLUMNS_ALL_EMPTY_REASON)
    # Empty records. It survives the restriction exemption: a narrowed
    # run that read a type's records as empty shells read no content either.
    # A type does not count when its content is PROVEN read elsewhere
    # (`empty_shell_proof`); any shortfall keeps it.
    if (empty_content_unproven(manifest)
            and RECORDS_EMPTY_REASON not in stored):
        stored.append(RECORDS_EMPTY_REASON)
    # A report answered empty where the records say it has rows. It
    # survives the restriction exemption: narrowed records are a SUBSET of
    # the file's, so a record they hold in a window is a row the report
    # owed whether or not the run claimed completeness.
    if (report_empty_types(manifest)
            and REPORT_EMPTY_REASON not in stored):
        stored.append(REPORT_EMPTY_REASON)
    if (report_empty_types(manifest, "unknown_expected")
            and REPORT_UNCOUNTABLE_REASON not in stored):
        stored.append(REPORT_UNCOUNTABLE_REASON)
    # An answer that names another window than the request's, or none we can
    # read. Survives the restriction exemption for the reason above: a
    # narrowed run's slice that answered another question is no answer.
    if (report_filter_types(manifest)
            and REPORT_FILTER_REASON not in stored):
        stored.append(REPORT_FILTER_REASON)
    if (report_filter_types(manifest, "unreadable")
            and REPORT_FILTER_UNREADABLE_REASON not in stored):
        stored.append(REPORT_FILTER_UNREADABLE_REASON)
    # The child-validity gate, recomputed from the plan and the measured
    # table rather than from the manifest's own copy of it: a hand-edited
    # `child_validity` block cannot add or remove the claim, and a root
    # written before the table existed has no `report_plan` at all, so
    # nothing is claimed about it. It survives the restriction
    # exemption for the columns' reason: a narrowed run that sends a request
    # QuickBooks refuses gets no report out of it either.
    if (isinstance(manifest.get("report_plan"), dict)
            and child_validity_violations()
            and CHILD_VALIDITY_REASON not in stored):
        stored.append(CHILD_VALIDITY_REASON)
    # A slice still refused at the end for a reason that is OURS.
    # Recomputed from the manifest's own aggregates, which are recomputed
    # from the sidecar and the learned lessons, and from the ten basic
    # reports' own entries. It survives the restriction exemption for the
    # child-validity reason's sake: a narrowed run that sent a request
    # QuickBooks would not take got no report out of it either.
    for kind, reason in (("ours", OUR_REFUSAL_REASON),
                         ("unclassified", UNCLASSIFIED_REFUSAL_REASON)):
        if our_refusal_types(manifest, kind) and reason not in stored:
            stored.append(reason)
    # An `error` slice is a slice nobody read, whichever
    # invocation recorded it. Recomputed from the per-type aggregates (the
    # sidecar's latest line per key).
    if (report_status_counts(None, manifest.get("report_types"))["error"] > 0
            and REPORT_ERRORED_REASON not in stored):
        stored.append(REPORT_ERRORED_REASON)
    # A point-in-time parent still `split` was never answered. From the
    # aggregates (the sidecar's latest line per key), like the error above.
    if (position_split_types(manifest)
            and POSITION_SPLIT_REASON not in stored):
        stored.append(POSITION_SPLIT_REASON)
    reconciliation = manifest.get("reconcile") or {}
    if reconciliation.get("restrictions"):
        return stored
    reasons = list(stored)
    # The types held back for a documented-Required child, recomputed from
    # the plan rather than from the manifest's own
    # `report_plan.documented.needs`, and only for a run that planned
    # reports. A narrowed run is exempt, above: it never claimed every report
    # type.
    if (isinstance(manifest.get("report_plan"), dict)
            and reports.required_child_needs()):
        reasons.append(HELD_BACK_REASON)
    # What counts is a type actually COMPARED, not a baseline that merely
    # had entries: a missing spike file gives total 0, and a baseline whose
    # every type is `excused` (the spike could not count any of them) gives
    # a total with nothing behind it. Both verified nothing. `mismatched` is
    # counted in because a mismatch IS a comparison -- it fails the run one
    # line above either way.
    matched = reconciliation.get("matched")
    compared = (matched if isinstance(matched, int)
                and not isinstance(matched, bool) else 0)
    compared += len(reconciliation.get("mismatched") or [])
    if compared <= 0:
        reasons.append("nothing_reconciled")
    # Both report shapes at once (`report_status_counts`): the ten basic
    # entries and the per-type aggregates. "Every report skipped"
    # means every entry of both, so a run that sent the plan and skipped the
    # ten -- or the other way round -- is not called a run that asked for
    # nothing.
    counts = report_status_counts(manifest.get("reports"),
                                  manifest.get("report_types"))
    total = sum(counts.values())
    if total and counts["skipped"] == total:
        reasons.append("every_report_skipped")
    # The absence the line above cannot see, because it counts ENTRIES: a
    # plan that planned nothing has none, so "every report skipped" is
    # vacuously true of nothing. Recomputed from the phase's own counter, and
    # deliberately read as "the key is there and says 0": a root whose
    # manifest has no `report_plan` at all predates the plan and never gave
    # a non-answer.
    planned = phase.get("planned")
    if (isinstance(planned, int) and not isinstance(planned, bool)
            and planned <= 0):
        reasons.append(EMPTY_REPORT_PLAN_REASON)
    return reasons


def exit_code(manifest):
    """1 when something needs a human: an unexpected error, a count mismatch,
    a missing type, or an unrestricted run that verified nothing
    (unverified_claims). A known gap alone is 0 — it is printed and counted,
    but it is the state of this company file, not a failure.

    A manifest without the classification (a run that died before it) falls
    back to the plain rule: any error entry is a failure. The completeness
    check is deliberately below that fallback: without `error_classes` the
    run never reached its verdict, so there is nothing to judge it on.
    """
    classes = manifest.get("error_classes")
    if not isinstance(classes, dict):
        return 1 if manifest.get("errors") else 0
    if classes.get("unexpected"):
        return 1
    if (manifest.get("reconcile") or {}).get("mismatched"):
        return 1
    if unverified_claims(manifest):
        return 1
    # The cross-checks (R2, R3, the posting pass). Recomputed from the
    # sections' own numbers, like the absence checks: a `TxnID` QuickBooks'
    # Journal names and no query returned, a transaction whose lines do not sum
    # to zero, a TrialBalance figure the detail postings do not add up to --
    # and equally a cross-check that could not be made at all.
    if crosscheck_failures(manifest):
        return 1
    return 0


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def dry_run_spike():
    """The newest saved spike result, for the dry run's own grid.

    Deliberately NOT `--spike`: that value is the caller's and is opened only
    after main()'s spelling refusal, so a dry run never touches it.
    This path is the newest baseline in `paths.baselines_dir()`, and a missing or
    unreadable result is None -- the grid then falls back to one fiscal year
    (see `report_grid`).
    """
    path = newest_spike_result()
    if not path:
        return None
    try:
        with open(path, encoding="utf-8") as handle:
            loaded = json.load(handle)
    except (OSError, ValueError):
        return None
    return loaded if isinstance(loaded, dict) else None


def report_grid(spike_result=None, year=None, month_name=None):
    """The FY-aligned grid the report plan is laid out on.

    Its fiscal years are the calendar years the RECORDS were read over: the
    union of the spike's own per-type dates, widened by `SLICE_WIDEN_YEARS`
    exactly as `Extractor.plan` widens a type's own range. So the report grid
    and the record slices describe the same extraction, and the grid is
    derived from the same measurement rather than written down. For example,
    transactions dated 2001 to 2027 give a grid from FY2000 to FY2028.

    Without a baseline there is nothing to derive from, and one fiscal year
    around `year` is used instead: enough to print every request shape, and
    the same convention the budget reports already follow in a dry run. A
    real run reads `Company.FirstMonthFiscalYear` and passes `month_name`;
    the default is an assumed January, which the plan lines say (the
    fiscal-year verification checks the first month against QuickBooks' own
    subtitle either way).
    """
    if spike_result is None:
        spike_result = dry_run_spike()
    span = overall_years(spike_dates(spike_result)
                         if isinstance(spike_result, dict) else None)
    if span:
        first = span[0] - SLICE_WIDEN_YEARS
        last = span[1] + SLICE_WIDEN_YEARS
    else:
        first = last = int(year or datetime.date.today().year)
    return report_requests.grid_for_years(first, last, month_name)


def documented_plan_lines():
    """What Intuit's documented tables did to the plan, as plan lines.

    Names come from our own generated tables only (report types, children,
    enumeration values), never from a response.
    """
    effect = reports.documented_effect()
    facts = reports.DOCUMENTED_VALIDITY.facts
    out = ["documented (ProGuide %s, pages %s, sha256 %s): %d rules that "
           "can filter a request (+%d Table 9-19 rules naming no IncludeColumn "
           "value); %d (type, child, value) left the plan that no measurement "
           "had removed, %d types sent with no report period (%s)"
           % (os.path.basename(facts.get("source-pdf", "none")),
              facts.get("pages", "-"), facts.get("source-sha256", "-")[:12],
              effect["rules"], effect["inert"], len(effect["removed"]),
              len(effect["undated"]), ", ".join(effect["undated"]) or "none")]
    needs = effect["needs"]
    if needs:
        out.append(
            "%d report types NOT SENT: Intuit documents a child as Required "
            "and this plan does not supply it (%s)"
            % (len(needs), ", ".join("%s needs %s" % (name, child)
                                     for name, child in sorted(needs.items()))))
    conflicts = effect["conflicts"]
    out.append("documented vs measured: %d conflicts (measured wins)%s"
               % (len(conflicts),
                  (": " + ", ".join(conflicts)) if conflicts else ""))
    return out


def report_plan_lines(spike_result=None, year=None, from_year=None,
                      to_year=None, cap=None, measured_only=False,
                      restrictions=()):
    """What a run says about the SIZE of the report plan, before it starts.

    The planned request count belongs in the run's own output, not only in a
    report: the basic reports ask for about a dozen requests and the plan
    asks for thousands, and the difference between a planned multi-hour run
    and one discovered at hour nine is whether the number was printed before
    it started (the request cap is what it is measured against).

    The plan is computed and printed before the first request, on every
    non-`--only` run (`main()` prints these lines), not only under
    `--dry-run`: an operator who starts the unattended run without a dry run
    first still sees the size, the grid, the month count and the probe's
    worst case.

    `measured_only` is the real run's rule: the grid is the one the run will
    actually lay the plan on (`report_calendar`, which honours
    `--from-year`/`--to-year`), and when there is none the lines say so
    instead of inventing one. The dry run keeps its fallback of one fiscal
    year around `year`, because its job is to print every request SHAPE.
    """
    cap = DEFAULT_MAX_REQUESTS if cap is None else int(cap)
    if measured_only:
        grid = report_calendar(spike_result, from_year, to_year)
        if grid is None:
            # See `report_calendar`: no measured span and no year window
            # means no grid, so the plan is not sent at all and the run fails
            # on `every_report_skipped`. Printing a grid here would describe
            # a plan that is not going to run.
            # This is the case the line exists for, and it is a gate as well
            # as a line: the ten basic reports still answer here, so
            # `every_report_skipped` stays quiet, and without
            # `EMPTY_REPORT_PLAN_REASON` the run would exit 0 having sent none
            # of the plan; the line is what saves the operator the hours.
            #
            # The promise is conditional on the SAME table that exempts a
            # narrowed run from that check: a diagnostic run told
            # "this will fail" and then exiting 0 teaches exactly the
            # distrust the refused-versus-skipped doctrine exists to prevent,
            # and this is the first line the operator reads on a real run.
            consequence = (
                "a narrowed run (%s) is exempt from that check, so this one "
                "can still exit 0" % ", ".join(restrictions)
                if restrictions else
                "this run will FAIL its own check (empty_report_plan)")
            return ["plan: no report grid (no measured record span and no "
                    "--from-year/--to-year), so NO report of the plan will "
                    "be sent and %s -- pass a --spike result that carries "
                    "transaction dates" % consequence]
    else:
        if spike_result is None:
            spike_result = dry_run_spike()
        grid = report_grid(spike_result, year)
    # The event-dated AuditTrail runs through today on an unwindowed
    # run; the records' own change times only widen it further once read.
    # The Cash GeneralLedger is laid out on the estimate's uniform stand-in
    # (no record is read yet); the run lays it out from its records.
    stand_in = report_requests.stand_in_month_rows(grid)
    planned = report_requests.plan(
        grid, require_verification=False,
        event_window=(None if from_year is not None or to_year is not None
                      else report_requests.event_window()),
        month_rows=stand_in)
    counts = report_requests.plan_counts(planned)
    cash_slices = sum(1 for item in planned
                      if item.report_type == CASH_LEDGER_REPORT_TYPE)
    shapes = report_requests.dry_run_shapes(grid)
    probe = report_requests.probe_worst_case()
    lines = [
        "plan: fiscal years %d-%d, first month %s: %d months, %d fiscal "
        "years, %d as-of dates" % (
            grid.first_fy, grid.last_fy,
            calendar.month_name[grid.first_month], len(grid.months()),
            len(grid.fy_years()), len(grid.as_of_dates())),
        "plan: %d report requests over %d report types, %d distinct request "
        "shapes printed" % (counts["total"], len(reports.PLAN_BY_TYPE),
                            len(shapes)),
        # The short plan, and what it rests on. Every type that is
        # not planned is a rendering whose rows the Journal or the records
        # carry, proven complete by the cross-checks -- never silently gone.
        "plan: %d report types planned, %d renderings not sent (their rows "
        "are in the Journal or the records -- their Cash views in the Cash "
        "GeneralLedger -- proven by %s; "
        "reports.RENDERINGS); the Cash GeneralLedger is proven by R2-Cash" % (
            len(reports.PLAN_BY_TYPE), len(reports.RENDERINGS),
            ", ".join(sorted({proof for entry in reports.RENDERINGS.values()
                              for proof in entry.proofs}))),
    ]
    lines += ["plan:     %-28s %5d" % (name, count)
              for name, count in sorted(counts.items()) if name != "total"]
    lines.append(
        "plan: + at most %d column-probe requests (%d types are sent "
        "IncludeColumn, %d candidates, at most %d each: the refusal search "
        "within its budget of %d, the column-map convergence over the %d "
        "quietest record months and one confirmation over the busiest; ~%d "
        "expected)"
        % (probe, len(report_requests.column_probe_types()),
           len(report_requests.column_candidates()),
           report_requests.probe_type_worst_case(),
           report_requests.PROBE_REQUEST_BUDGET,
           report_requests.PROBE_PERIODS, report_requests.probe_expected()))
    # The Cash GeneralLedger's slices depend on records not read yet.
    lines.append(
        "plan: the Cash GeneralLedger is %d row-sized slices here (a uniform "
        "stand-in of %d data rows a month, forecast x%d, cap %d rows, never "
        "across a fiscal-year end); the run lays them out from its extracted "
        "transactions (fiscal quarters without them) and the upper bound "
        "counts one per month, %d"
        % (cash_slices, next(iter(stand_in.values()), 0),
           report_requests.CASH_FORECAST_FACTOR,
           report_requests.CASH_LEDGER_ROW_CAP, len(grid.months())))
    # The whole phase, which is what the pre-flight weighs against the cap --
    # the same function, so the dry run cannot print one number while the
    # run refuses on another. A real run (`measured_only`) sizes from its own
    # baseline only, never from a saved one of any company file: the dry run
    # has already put its own planning baseline into `spike_result` above.
    size = report_plan_size(spike_result,
                            from_year=from_year, to_year=to_year)
    lines.append(
        "plan: + %d basic report requests + at most %d fiscal-year "
        "verification requests" % (size["legacy"], size["verification"]))
    lines.append(
        "plan: upper bound %d requests against --max-requests %d (%s)"
        % (size["total"], cap, preflight_refusal(size, cap) or "fits"))
    # The time, before the hours start: a ROUGH estimate from the default
    # per-request and per-row rates (`report_requests.estimate`), the record
    # phase scaled by the baseline's own record count.
    records = spike_record_count(spike_result)
    expected = report_requests.estimate(
        planned, probe=report_requests.probe_expected_by_type(),
        legacy=size["legacy"],
        verification=size["verification"], records=records)
    lines.append(
        "plan: rough estimate %d min for the reports (%d min at default "
        "per-request and per-row rates, %d min assumed for %d types with no "
        "rate of their own and the probe)" % (
            round(expected["seconds"] / 60), round(expected["measured"] / 60),
            round(expected["assumed"] / 60),
            len(expected["assumed_types"])))
    if records is None:
        lines.append(
            "plan: no record-phase estimate: there is no spike baseline "
            "for this company file to count records from")
    else:
        lines.append(
            "plan: rough estimate ~%d min for the %d records the baseline "
            "counted (~%.3f s a record), ~%.1f h in all; the real time "
            "depends on the company file and the machine"
            % (round(expected["record_seconds"] / 60), records,
               report_requests.RECORD_SECONDS_PER_RECORD,
               expected["with_records"] / 3600))
    # What the plan rests on: the per-type child-validity measurement. On the
    # same line as the size, because both are facts about the plan that an
    # operator has to see before the hours start -- and because a plan whose
    # pairs are mostly `unmeasured` is a plan that may still lose a whole
    # report type to a 3151.
    coverage = reports.child_validity_coverage()
    header = reports.child_validity_header()
    lines.append(
        "plan: child validity: %d of %d (type, child) pairs measured "
        "accepted, %d never measured, %d still planned that QuickBooks "
        "refused or Intuit documents as invalid; %d types refused in every "
        "shape the measured run sent (table: %s)"
        % (coverage["accepted"], coverage["pairs"], coverage["unmeasured"],
           coverage["refused"], len(coverage["types_refused_whole_shape"]),
           header.get("source", "none")))
    # The documented layer (ProGuide Tables 9-11 to 9-19) on its own lines:
    # what it took out of the plan, the types it holds back because their
    # documented-Required child is not supplied, and every place where a
    # measurement overrules it (measured beats documented).
    for line in documented_plan_lines():
        lines.append("plan: " + line)
    # The POSITIVE half on its own line, because it is the number the
    # operator's "will next time be frictionless?" is actually asking about:
    # a request on a `measured` shape needs no discovery and can refuse
    # nothing but a 3250, while every `unmeasured` request is a shape nobody
    # has asked for yet. 3151/3152 are facts about QuickBooks' report engine
    # (a Journal is transactions as entered, so it refuses `ReportBasis` on
    # every company file), so they are in the table once and for all and a
    # new company file inherits them; only the file's own disabled features are
    # re-measured, immediately and with no records behind them.
    provenance = reports.shape_provenance(planned=planned)
    lines.append(
        "plan: shapes: %d requests on a MEASURED shape (%d types), %d never "
        "measured (%d types), %d partly; %d types' accepted columns are a "
        "floor (the probe was bounded)"
        % (provenance["requests"]["measured"], provenance["types"]["measured"],
           provenance["requests"]["unmeasured"],
           provenance["types"]["unmeasured"],
           provenance["requests"]["partly_measured"],
           provenance["provisional"]))
    redundant = report_requests.redundant_slices(grid)
    if redundant:
        lines.append(
            "plan: %d slices NOT sent, because another slice carries the "
            "identical request (%s)"
            % (len(redundant),
               ", ".join("%s = %s" % pair for pair in redundant[:2])))
    if not measured_only and not isinstance(spike_result, dict):
        # The dry run's own default: no baseline to derive the record span
        # from, so the grid is one fiscal year around `year`, and it says so.
        lines.append(
            "plan: no spike baseline was found, so the grid above is the dry "
            "run's default of one fiscal year; run `ledgerferry count` first "
            "to plan over the company file's own years")
    # The first month above is an assumption (January) in a dry run and in the
    # pre-flight, because `Company.FirstMonthFiscalYear` is only known once the
    # records are read. The grid's SIZE does not depend on it -- the fiscal
    # years do, and the fiscal-year verification checks them against
    # QuickBooks' own subtitle before one planned request goes out.
    lines.append(
        "plan: the first month above is assumed (%s), not read; the run "
        "re-derives it from Company.FirstMonthFiscalYear and it is verified "
        "against QuickBooks' own report subtitle"
        % report_requests.FIRST_MONTH_FISCAL_YEAR_ASSUMED)
    return lines


def report_calendar(spike_result=None, from_year=None, to_year=None,
                    month_name=None):
    """The fiscal-year grid a run's reports are laid out on.

    `--from-year`/`--to-year` win, exactly as they do for the record slices
    (`Extractor.plan` checks them first): a run told to read 2015 only must
    not take its reports over the fiscal years it read no record for, because
    the reports would then describe periods the extraction never covered.
    Otherwise the years are the spike's own, widened by `SLICE_WIDEN_YEARS` --
    the same span the record slices use, which is what makes the report grid
    and the records describe one extraction.

    **None when there is nothing to derive a grid from**: no spike dates and
    no year window at all (one given year is enough -- see below). The
    plan is then not sent, which is deliberate: a guessed grid (one fiscal
    year around today) would spend hours of requests on periods nobody asked
    about. The gate for the unsent plan is `EMPTY_REPORT_PLAN_REASON` and
    **not** `every_report_skipped`, which counts report entries and so is
    vacuously satisfied by a plan with none. The run does **not** fail
    either way: a narrowed run is exempt from that absence exactly as it
    is from the other two, which is why the plan line says so rather than
    promising a failure.

    One function, because two derivations of one grid drift: the pre-flight
    in `main()` weighs the plan this builds, and the phase sends the plan this
    builds.
    """
    result = spike_result if isinstance(spike_result, dict) else {}
    span = overall_years(spike_dates(result))
    first = from_year if from_year is not None else (
        span[0] - SLICE_WIDEN_YEARS if span else None)
    last = to_year if to_year is not None else (
        span[1] + SLICE_WIDEN_YEARS if span else None)
    # ONE given year is enough for a grid. If the two ends fell back to the
    # spike span INDEPENDENTLY, `--from-year 2015` with a dateless baseline
    # (or with no `--spike` at all, which a narrowed run may legitimately
    # omit) would leave `last` None and answer None: no grid, none of the
    # plan sent, and exit 0 because a year window is a restriction -- while
    # the printed reason would say "no measured record span and no
    # --from-year/--to-year" although a year window *was* given. So the open
    # end is closed from the run's own year instead (the spike span first,
    # where there is one): an operator who gave one bound meant it, and
    # `grid_for_years` keeps the FY naming.
    this_year = datetime.date.today().year
    if first is None and last is not None:
        first = min(last, this_year)
    elif last is None and first is not None:
        last = max(first, this_year)
    if first is None or last is None or last < first:
        # Neither end could be derived (no span, no year window), or the
        # window runs backwards. Both are "no grid", and the plan is not sent.
        return None
    return report_requests.grid_for_years(first, last, month_name)


def report_plan_size(spike_result=None, month_name=None, entries=None,
                     from_year=None, to_year=None):
    """What the report phase will cost, computed before the first request.

    "Don't discover the size late" is the plan's job, not the cap's. The
    plan is arithmetic over the registry, so the number is known at second
    zero -- and `preflight_refusal()` refuses to START a run that cannot fit
    under the cap, which is a fail-fast instead of an abort at hour nine.

    Four figures, not two. The obvious figure is "planned + worst-case probe";
    a run also sends the ten basic reports with their per-year budget
    requests and the fiscal-year verification, and a pre-flight that
    undercounts its own run misleads the operator. The basic-report figure
    is an upper bound (one calendar year more than `report_period` derives),
    which is the right direction for a guard.
    """
    grid = report_calendar(spike_result, from_year, to_year, month_name)
    if grid is None:
        # No grid, no plan and no probe (see `report_calendar`); the ten
        # basic reports have no period to derive either, so they are skipped.
        return {"planned": 0, "probe": 0, "legacy": len(REPORTS),
                "verification": 0, "total": len(REPORTS)}
    # The Cash GeneralLedger at its largest, one slice per month -- its
    # row-sized slices come from records this pre-flight has not read.
    planned = len(report_requests.plan(
        grid, require_verification=False, entries=entries,
        event_window=(None if from_year is not None or to_year is not None
                      else report_requests.event_window()),
        month_rows=report_requests.every_month_apart(grid)))
    probe = report_requests.probe_worst_case()
    verification = len(report_requests.fiscal_year_verification(grid))
    first, last = grid.span()
    legacy = len(REPORTS) + 2 * (int(last[:4]) - int(first[:4]) + 1)
    return {"planned": planned, "probe": probe, "legacy": legacy,
            "verification": verification,
            "total": planned + probe + legacy + verification}


def preflight_refusal(size, cap):
    """Why this run must not start, or None.

    It names both figures and the cap, because the operator's next step is
    either to raise `--max-requests` or to narrow the run, and neither is
    choosable from "too big".
    """
    if size["total"] <= int(cap):
        return None
    return ("the report phase would send up to %d requests (%d planned + at "
            "most %d column-probe + %d basic reports + %d fiscal-year "
            "verification) and --max-requests is %d. Nothing was sent. Raise "
            "the cap or narrow the run."
            % (size["total"], size["planned"], size["probe"], size["legacy"],
               size["verification"], int(cap)))


# What an unrestricted run loses when its baseline cannot be read, one line per
# consequence. All three are knowable at second zero, so they are named before
# the run starts instead of being discovered at its END, after the hours: the
# pre-flight's own rule, "don't discover the size late", applies verbatim to
# the baseline the size is derived from.
BASELINE_CONSEQUENCES = {
    # No transaction count here: with the baseline unreadable the run knows
    # none, and a constant would be one company's figure printed on every
    # company file.
    "slices": "every sliced type would be read as ONE unfiltered request "
              "(every transaction of that type in one response)",
    "reports": "no report grid could be derived, so not one request of the "
               "report plan would be sent",
    "reconcile": "no type could be compared against a baseline, so the run "
                 "would verify nothing (nothing_reconciled)",
}


def invocation_restrictions(args):
    """The RESTRICTION_ARGUMENTS flags this invocation carries.

    `restrictions_of()` answers the same question about the extraction a
    MANIFEST describes (so a `--reports-only` run is judged by the root it
    reads); this one answers it about the command line, which is what the
    pre-flight and the plan lines have before anything is read. One table,
    two readers, no second list of flags.
    """
    return [flag for key, flag in RESTRICTION_ARGUMENTS
            if getattr(args, key, None) not in (None, [], False)]


def plan_line_restrictions(args, root, spike_result=None):
    """Which flags make THIS run's report plan a non-claim.

    The authority has to be the one `unverified_claims()` uses, and for
    `--reports-only` that is the ROOT's own manifest rather than this command
    line (`restrictions_of`): a `--reports-only --limit 5` run narrows
    nothing about the extraction it describes, so its plan is still judged as
    a completeness claim. Such a run exits **1** on `empty_report_plan`
    while its command line carries `--limit`, so reading the command line
    here would make the printed line promise the opposite of the verdict. A
    run that writes its own manifest records these same flags in it, so the two
    agree there.
    """
    if getattr(args, "reports_only", None):
        return restrictions_of(Store(root).load_manifest(), spike_result)
    return invocation_restrictions(args)


def baseline_refusal(path, result, args):
    """Why an unrestricted run must not start without a usable baseline.

    `_load_spike` answers `(path, None)` for a missing, unreadable or
    non-object spike result. Without this refusal the run would carry on:
    `_load_slices` returns {} so every sliced type falls back to the
    unfiltered read, `report_calendar` returns None so no report request is
    sent, and `report_plan_size` reports a small total so the pre-flight
    lets the run start. The failure would be loud (`nothing_reconciled` and
    `every_report_skipped`), but it would arrive hours later.

    A **narrowed** run is exempt, by the same table that exempts it from the
    completeness claims (`RESTRICTION_ARGUMENTS`): it never claimed to be
    complete, a year window gives it a grid of its own, and a baseline-free
    run is how `--from-year`/`--to-year` is meant to be used. There is
    deliberately no flag to force an unrestricted baseline-free run: it has
    no honest outcome -- the run fails it at the end either way -- so a flag
    would only move the same failure later.

    The message names the consequences that apply, because the operator's
    next step differs per consequence (a fresh spike, a corrected `--spike`,
    or a year window).
    """
    if invocation_restrictions(args):
        return None
    if isinstance(result, dict):
        # A baseline that CAN be read is judged by what the run verified, not
        # here -- and that judgement covers the case of a result that parses
        # and carries counts but not one transaction date: it gives no grid,
        # so none of the planned reports is sent while the ten basic reports
        # still answer and keep `every_report_skipped` quiet.
        # `EMPTY_REPORT_PLAN_REASON` is the gate for it, so an unrestricted
        # run of that shape exits 1; the plan line says so before the COM
        # connection.
        return None
    applies = ["reports", "reconcile"]
    if not getattr(args, "reports_only", None):
        applies.insert(0, "slices")
    where = ("--spike %s" % spike._file_name(path) if path
             else "no --spike was given and %s holds none for this company "
             "file" % paths.baselines_dir())
    return ("this run is unrestricted and its baseline cannot be read (%s), "
            "so it is doomed before the first request: %s. Nothing was sent. "
            "Run `ledgerferry count` with this version and pass its result as "
            "--spike, "
            "or narrow the run (--only / --from-year / --to-year)."
            % (where, "; ".join(BASELINE_CONSEQUENCES[key]
                                for key in applies)))


def dry_run_requests(qbxml, year=None, targets=None, spike_result=None):
    """(label, full request XML) for every request this tool can send.

    A sliced family gets BOTH shapes `Extractor.plan` can produce: one year
    slice, and the unfiltered `("all", "")` slice it falls back to when there
    is no date of its own and no baseline to borrow a span against. The
    unfiltered one has to be emitted here: the **XSD gate** validates exactly
    what this function emits, so a shape printed nowhere is a shape the gate
    never checks. (The capability gate compares the schema's content models
    against the children `request_body` really emits. It builds its own
    requests from `TARGETS` rather than reading this function's output, so
    the two gates stay independent.) It is not a hypothetical shape: it is
    what a sliced type with no number in the baseline is read with. The
    iterator's own `MaxReturned` rides on the request, not on the filter we
    drop, so the unfiltered variant is what a real run sends, verbatim.
    """
    year = year or datetime.date.today().year
    items = []
    for base in targets or TARGETS:
        if base.params:
            # One shape per parameterised request, with a placeholder where
            # a record's ListID goes: the reference is data, the shape is
            # the contract. A real run sends one per record.
            plans = parameter_slices(base.name, [PLACEHOLDER_LIST_ID],
                                     as_of="%04d-12-31" % year)
        elif base.date_filter:
            # Every shape the cross-type TransactionQuery can be planned as:
            # the open-ended `before`, a year, the open-ended `after`, and
            # the unsliced read it falls back to without a span.
            plans = (transaction_slices(year, year, open_ends=True,
                                        base=base.filters)
                     + [("all", base.filters)])
        elif base.family in SLICED_FAMILIES:
            plans = [(str(year), txn_date_range("%04d-01-01" % year,
                                                "%04d-12-31" % year)),
                     ("all", "")]
        elif base.name == FORM1099_TYPE:
            # Every FormType slice, so the XSD gate validates each one
            # (`all`, then MISC and NEC; see form1099_slices).
            plans = form1099_slices()
        else:
            # At the version being printed, so `--dry-run --qbxml 18.0` shows
            # the TxnDeleted request a real 18.0 run sends.
            plans = [("all", target_filters(base, qbxml))]
        # The gap variants are printed unconditionally -- this is what the
        # tool CAN send, and the XSD gate validates exactly what this
        # function emits, so a variant it never printed would be a shape the
        # gate never checked.
        variants = (GAP_VARIANTS.get(base.name, ())
                    + SLICE_VARIANTS.get(base.name, ()))
        plans = list(plans) + [(label, filters)
                               for label, filters, _o in variants]
        # `shape` is the target ONE slice is built from -- a gap variant may
        # override Target fields -- and it never escapes this loop. The
        # `if ... .iterator` below must not read whichever slice happened to
        # come last: with Lead's variants reordered so that `plain` (which
        # sets iterator=False) was last, the one `(iterator stop)` request
        # would silently disappear from the dry run -- i.e. from the only
        # input the XSD gate ever sees. Order-independence is pinned by
        # test_the_iterator_stop_request_does_not_depend_on_variant_order.
        # `checked_slice_plan` and not a bare iteration: the dry run is the
        # one thing that runs without QuickBooks, so a label that
        # `manifest.json` would refuse must stop HERE rather than on the
        # operator's company file. It is the only label check that costs
        # nothing and needs no QuickBooks.
        for label, filters in checked_slice_plan(plans):
            shape = base
            for name, _f, overrides in variants:
                if name == label and overrides:
                    shape = base._replace(**overrides)
            if shape.iterator:
                items.append(("%s %s %s (iterator start)" % (
                    shape.family, shape.name, label),
                    request_body(shape, iterator="Start", filters=filters)))
                items.append(("%s %s %s (iterator continue)" % (
                    shape.family, shape.name, label),
                    request_body(shape, iterator="Continue",
                                 iterator_id="ITERATOR-ID-FROM-START",
                                 filters=filters)))
            items.append(("%s %s %s (plain)" % (
                shape.family, shape.name, label),
                request_body(shape, filters=filters, use_iterator=False)))
        if base.owner_id:
            # The OwnerID list a real run sends once DataExtDef has named
            # more owners than `0`: validated as a list, with a
            # GUID-shaped placeholder beside the public owner.
            label, filters = plans[0]
            items.append(("%s %s %s (every DataExtDef owner)" % (
                base.family, base.name, label),
                request_body(base, filters=filters, use_iterator=False,
                             owners=PUBLIC_OWNERS + (PLACEHOLDER_OWNER,))))
        if base.iterator:
            # The stop request carries no filter of its own, so it is one
            # request per target whatever the slice plan is -- which is why
            # it reads `base` and not a per-slice shape.
            items.append(("%s %s (iterator stop)" % (
                base.family, base.name),
                query_body(query_name(base), iterator="Stop",
                           iterator_id="ITERATOR-ID-FROM-START")))
    first, last = "%04d-01-01" % year, "%04d-12-31" % year
    # One year of period means one fiscal year of budget reports: enough to
    # show their shape, while a real run sends one per year it covered.
    for report in report_plan(first, last):
        items.append(("report %s %s" % (report.request, report_key(report)),
                      report_body(report, first, last)))
    # The plan, one request per distinct SHAPE (report_requests.
    # dry_run_shapes): thousands of requests that differ only in two dates
    # would be neither readable nor worth validating thousands of times, and
    # the period values are data where the shape is the contract -- the same
    # rule the record queries follow. The planned COUNT is printed next to
    # them by `report_plan_lines`, so the size of the run is known before it
    # starts.
    #
    # `schema_coverage.sent_requests()` reads the request tags out of this
    # function (a retired entry that nothing emits shows up in
    # `gaps()["unreachable"]`).
    grid = report_grid(spike_result, year)
    for planned in report_requests.dry_run_shapes(grid):
        items.append(("plan %s %s (%s)" % (planned.request, planned.key,
                                           planned.scheme),
                      report_requests.request_body(planned)))
    # Each request in the container it is a member of: the three
    # subscription queries are QBXMLSubscriptionMsgsRq members, every other
    # request a QBXMLMsgsRq one (qbxml.envelope_for).
    return [(label, envelope_for(_DRY_RUN_TAG_RE.match(body).group(1),
                                 qbxml, body))
            for label, body in items]


_DRY_RUN_TAG_RE = re.compile(r"<(\w+?)QueryRq[\s/>]")


def _qbxml_arg(value):
    if not QBXML_VERSION_RE.match(value):
        raise argparse.ArgumentTypeError("expected like 13.0")
    return value


def _type_arg(value):
    if value not in TARGETS_BY_NAME:
        raise argparse.ArgumentTypeError("unknown type: %s" % value[:40])
    return value


def _year_arg(value):
    try:
        year = int(value)
    except ValueError:
        raise argparse.ArgumentTypeError("expected a year") from None
    if not 1900 <= year <= 2200:
        raise argparse.ArgumentTypeError("year out of range")
    return year


def _max_requests_arg(value):
    try:
        count = int(value)
    except ValueError:
        raise argparse.ArgumentTypeError("expected a number") from None
    if count < 1:
        raise argparse.ArgumentTypeError("the cap must be positive")
    return count


def _stall_seconds_arg(value):
    """0 (off) or MIN_STALL_SECONDS..MAX_STALL_SECONDS.

    The floor is not paternalism: a threshold below the slowest measured
    answered slice family would print the stall line during ordinary work,
    and a line that cries wolf is how an operator learns to ignore it (the
    refused-versus-skipped argument, one level up). Turning the watch off
    entirely is honest and is recorded in `manifest.json -> arguments`, so a
    quiet run and an unwatched run cannot be confused.
    """
    try:
        seconds = int(value)
    except ValueError:
        raise argparse.ArgumentTypeError("expected a number") from None
    if seconds == 0:
        return 0
    if not MIN_STALL_SECONDS <= seconds <= MAX_STALL_SECONDS:
        raise argparse.ArgumentTypeError(
            "expected 0 (off) or %d..%d seconds"
            % (MIN_STALL_SECONDS, MAX_STALL_SECONDS))
    return seconds


def _limit_arg(value):
    try:
        limit = int(value)
    except ValueError:
        raise argparse.ArgumentTypeError("expected a number") from None
    if limit < 1:
        raise argparse.ArgumentTypeError("limit must be positive")
    return limit


def _default_root():
    # Local time, the clock the operator reads: the folder name says when the
    # run started on this PC (the window stamps its default the same way).
    stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    return os.path.join(DEFAULT_ROOT, stamp)


def parse_args(argv):
    parser = argparse.ArgumentParser(
        description="Read-only full extract of a QuickBooks Desktop company "
                    "file.")
    parser.add_argument("--out", help="extract root (default %s\\<local time stamp>)"
                                      % DEFAULT_ROOT)
    parser.add_argument("--resume", help="continue a previous extract root")
    parser.add_argument("--reports-only", dest="reports_only", metavar="ROOT",
                        help="run the report queries and the reconciliation "
                             "against an existing extract root; reads no "
                             "records")
    parser.add_argument("--spike", help="a saved baseline count (JSON "
                                        "written by `ledgerferry count`) to "
                                        "use instead of counting")
    parser.add_argument("--company-file", dest="company_file", metavar="PATH",
                        help="the company file (.QBW) the FIRST session "
                             "opens, as a plain absolute local path (forward "
                             "slashes are fine). With QuickBooks closed, "
                             "BeginSession on a path starts it in the "
                             "background (unattended mode, admin-authorized) "
                             "so nobody has to open it first. Without it the "
                             "first session opens the file QuickBooks has "
                             "open; --resume and --reports-only "
                             "use the path their root recorded. A "
                             "QuickBooks that reports a different file open "
                             "is refused before anything is read")
    parser.add_argument("--only", action="append", type=_type_arg, default=None,
                        metavar="TYPE", help="read only this type (repeatable)")
    parser.add_argument("--limit", type=_limit_arg,
                        help="stop a type after N records (trial runs)")
    parser.add_argument("--from-year", type=_year_arg, dest="from_year")
    parser.add_argument("--to-year", type=_year_arg, dest="to_year")
    parser.add_argument("--attachments", choices=("copy", "index", "skip"),
                        default="copy")
    parser.add_argument("--qbxml", type=_qbxml_arg,
                        help="pin the qbXML version (default: the highest the "
                             "host reports)")
    parser.add_argument("--max-requests", type=_max_requests_arg,
                        dest="max_requests", default=DEFAULT_MAX_REQUESTS,
                        metavar="N",
                        help="hard cap on the report phase's requests "
                             "(default %d). On reaching it the run stops, "
                             "records request_cap_reached and exits non-zero; "
                             "a plan that does not fit under it is refused "
                             "before the first request" % DEFAULT_MAX_REQUESTS)
    parser.add_argument("--retry-refused", action="store_true",
                        dest="retry_refused",
                        help="re-ask the report slices a previous invocation "
                             "recorded as refused with a code whose cause is "
                             "our own request (%s), once each. A 3250 feature "
                             "gap and a `done` slice are never re-asked, and "
                             "a slice re-asked once is never re-asked again"
                             % ", ".join(str(code)
                                         for code in RETRY_REFUSED_CODES))
    parser.add_argument("--gap-variants", action="store_true",
                        dest="gap_variants",
                        help="also send the other legal request shapes the "
                             "schema offers a known-gap type (today: Lead). "
                             "A diagnostic: it reads a type several times "
                             "over, so the run is not reconciled")
    parser.add_argument("--stall-seconds", type=_stall_seconds_arg,
                        dest="stall_seconds", default=DEFAULT_STALL_SECONDS,
                        metavar="N",
                        help="print a STALL line when no slice has been "
                             "recorded for N seconds (default %d, 0 turns it "
                             "off). It detects and reports; it never aborts a "
                             "request. The line names the slice in flight, "
                             "the silence in seconds and the --resume command"
                             % DEFAULT_STALL_SECONDS)
    parser.add_argument("--no-auto-recover", action="store_false",
                        dest="auto_recover", default=True,
                        help="when QuickBooks shows its Unrecoverable Error "
                             "dialog, only print the CRASHED line and wait. "
                             "By default the run clicks Don't Send "
                             "itself (never Send), acknowledges the "
                             "terminating dialog, ends that QuickBooks "
                             "process if it neither exits nor answers within "
                             "%ds, and reopens the company file. Needs the "
                             "stall watch (--stall-seconds not 0)"
                             % AUTO_RECOVER_EXIT_SECONDS)
    parser.add_argument("--dry-run", action="store_true",
                        help="print every request this tool can send; no "
                             "QuickBooks, no COM")
    args = parser.parse_args(argv)
    args.slices_source = "none"
    return args


def _resolve_root(args):
    """(root, problem message). --resume keeps a root, --out starts one,
    --reports-only adds to a finished one.

    Nothing here asks the filesystem about the caller's path beyond
    `abspath`, which is lexical: the spelling refusal (refuse_root, exit 5)
    has to come first, so a UNC or device spelling is never handed to the
    SMB client by a directory probe. The per-flag probes live in
    reports_only_problem and resume_problem, which main calls after the
    refusals.
    """
    if args.reports_only:
        if args.out or args.resume:
            return None, ("--reports-only cannot be combined with --out or "
                          "--resume")
        return os.path.abspath(args.reports_only), None
    if args.resume and args.out and os.path.abspath(args.resume) != os.path.abspath(args.out):
        return None, "--out and --resume name different directories"
    if args.resume:
        return os.path.abspath(args.resume), None
    return os.path.abspath(args.out or _default_root()), None


def reports_only_problem(root):
    """Why this root cannot be the target of --reports-only, or None.

    These are the two probes that have to wait for refuse_root: a spelling
    refusal is exit 5 and must cost nothing, while `os.path.isdir` of
    `\\\\host\\share\\extract` already dials `host`.
    """
    if not os.path.isdir(root):
        return "%s is not a directory" % root
    if not os.path.exists(os.path.join(root, "manifest.json")):
        return ("%s holds no manifest.json, so it is not an extract root"
                % root)
    return None


def spike_refusal(path):
    """The message for a --spike value that is not a plain local path.

    Its own function so the wording stays next to refuse_root's, and so the
    refusal can be tested without running main().
    """
    return ("%s is not a plain local path (X:\\...). --spike is opened "
            "directly, and a device path (\\\\?\\...) or a UNC share "
            "(\\\\host\\share\\...) would make Windows resolve and "
            "authenticate to that host before this tool read one byte. Pass "
            "a plain local path." % path)


def resume_problem(root):
    """Why a fresh --out root cannot be started, or None.

    One probe, and the reason it is here rather than in `_resolve_root`:
    `os.path.exists` of `\\\\host\\share\\extract\\checkpoint.json` makes the
    Windows SMB client resolve `host` and authenticate to it, so the
    Windows account name, domain and an NTLMv2 response would leave the
    machine for a path the tool is about to refuse on its spelling alone. A
    shell can mangle a path into exactly that shape, so the order is the
    guarantee: refuse_root first, probes after. Same rule as
    reports_only_problem.

    It is not called for --resume, where a checkpoint is the point.
    """
    if os.path.exists(os.path.join(root, "checkpoint.json")):
        return ("%s already holds a checkpoint; continue it with --resume"
                % root)
    return None


def recorded_company_file(root):
    """The company file path a previous run of this root accepted, or None.

    Read from `manifest.json -> arguments.company_file_path`, and only
    through the spelling check every `--company-file` goes through: a
    manifest is a file on disk, and a path read from it is not trusted more
    than one typed. A root with no manifest, an unreadable one, one from
    before the key existed or one whose path fails the spelling gives None, and
    the first open is then the one it always was (`""`).
    """
    try:
        with open(os.path.join(root, "manifest.json"),
                  encoding="utf-8") as handle:
            manifest = json.load(handle)
    except (OSError, ValueError):
        return None
    arguments = manifest.get("arguments") if isinstance(manifest, dict) else None
    recorded = (arguments.get("company_file_path")
                if isinstance(arguments, dict) else None)
    if not isinstance(recorded, str):
        return None
    path, refusal = company_file_spelling(recorded)
    return None if refusal else path


def open_first_session(holder, named, recorded):
    """Open the run's first session, naming a company file where one is known.

    * `named` (--company-file, already spelling-checked and existing), or
      failing that `recorded` (a --resume/--reports-only root's manifest):
      that path first, then `""` (`qbxml.first_open_paths`, the order
      `reopen()` makes). With the file already open in QuickBooks,
      BeginSession(<path>) fails fast ("Could not start QuickBooks.") and
      BeginSession("") opens it, so a
      path-only first open could never attach to a QuickBooks someone had
      already opened. `""` can open any file, which is why `main` compares
      what is open with what was named before one request is sent.
    * neither: `""`, unchanged.
    """
    paths = qbxml.first_open_paths(named or recorded)
    for index, path in enumerate(paths):
        try:
            return holder.open(path)
        except QBError:
            if index == len(paths) - 1:
                raise


def _load_spike(args, company_file=None):
    """(path, result) of the spike result both the slices and the
    reconciliation read, as far as it is known before the session opens.

    `--spike` is the explicit override and is read as given: a missing or
    unreadable file is (path, None), and the run goes on (or is refused by
    `baseline_refusal`). A full run without it counts the file itself once
    the session is open (`count_baseline`), so it reads nothing here. A
    narrowed run uses the newest saved baseline counted on `company_file`
    (`find_baseline`); with no company file known yet there is none, and
    `main()` chooses it once the session has said which file is open,
    because another company's baseline must never be used."""
    if args.spike:
        return args.spike, _read_spike_result(args.spike)
    if auto_baseline_wanted(args) or not company_file:
        return None, None
    return find_baseline(company_file)


# What a refusal says about the requests already sent, when the run counted
# the company file before it (`count_baseline`): the count's own requests
# went out, nothing else did.
NOTHING_SENT = "Nothing was sent."
ONLY_COUNT_SENT = ("Only the count's requests were sent; no record or report "
                   "was read and no extract root was created.")


def _baseline_checks(args, root, spike_path, spike_result, counted=False):
    """The refusals and lines that rest on the baseline, before anything is
    created: `baseline_refusal`, the pre-flight and the plan lines.
    Returns an exit code to stop with, or None. `counted`: the run already
    sent its count's requests, and a refusal says so."""
    for refusal in (baseline_refusal(spike_path, spike_result, args),
                    None if args.only else preflight_refusal(
                        report_plan_size(spike_result,
                                         from_year=args.from_year,
                                         to_year=args.to_year),
                        args.max_requests)):
        if refusal:
            if counted:
                refusal = refusal.replace(NOTHING_SENT, ONLY_COUNT_SENT)
            print("error: %s" % refusal, file=sys.stderr)
            return 2
    if args.only:
        return None
    for line in report_plan_lines(spike_result,
                                  from_year=args.from_year,
                                  to_year=args.to_year,
                                  cap=args.max_requests,
                                  measured_only=True,
                                  restrictions=plan_line_restrictions(
                                      args, root, spike_result)):
        print(line)
    return None


def _load_slices(args, path, result):
    """Fill args.slices_source and return the per-type year ranges."""
    if args.from_year is not None and args.to_year is not None:
        args.slices_source = "arguments"
        return {}
    dates = spike_dates(result)
    if not dates:
        return {}
    args.slices_source = "spike:" + spike._file_name(path)
    return dates


def main(argv=None, processor=None, probe=None, public_root=None, clock=None,
         desktop=None, service=None):
    """`clock` is the fourth test seam, beside `processor`, `probe` and
    `public_root`: it is the monotonic clock `StallWatch` reads, and nothing
    else uses it. A suite that proved the stall detector with the real clock
    would have to sleep for the threshold. `desktop` is the fifth: the
    windows and processes the crash watch reads and the automatic recovery
    acts on (`Win32Desktop`'s interface); None is the real desktop.
    `service` is the sixth: a no-argument callable returning the
    Windows state number of QBCFMonitorService (`qbxml.service_state`); None
    reads the real service manager, read-only."""
    args = parse_args(argv)

    if args.dry_run:
        printed = 0
        try:
            requests = dry_run_requests(args.qbxml or DEFAULT_QBXML)
        except SliceLabelError as exc:
            # The one clean line a sibling refusal prints, not a
            # traceback. Nothing was printed or sent yet.
            print("error: %s" % _message(exc), file=sys.stderr)
            return 2
        for label, xml in requests:
            # Each through the guard its real send goes through: the three
            # subscription queries through ProcessSubscription's own.
            qbxml.validate_outgoing_any(xml)
            print("-- %s" % label)
            print(xml)
            printed += 1
        print("printed: %d request shapes" % printed)
        for line in report_plan_lines():
            print(line)
        return 0

    # The application name QuickBooks is asked to authorize
    # (LEDGERFERRY_APP_NAME): an unusable override is a usage error, refused
    # before anything else is looked at.
    app, refusal = qbxml.app_name()
    if refusal:
        print("error: %s" % refusal, file=sys.stderr)
        return 2

    # The spelling refusal applies to every path argument, and --spike is
    # checked first because it is the one path this function opens without
    # ever comparing it against anything. `is_local_path` answers
    # False on the two-separator spellings before it touches the
    # filesystem, so a `\\host\share\x.json` costs no SMB resolve and no
    # NTLM handshake. Without this, _load_spike would open it and swallow the
    # OSError, so the credentials would leave the machine and the run would
    # continue with no sign of it.
    if args.spike and not is_local_path(args.spike):
        print("error: %s" % spike_refusal(args.spike), file=sys.stderr)
        return 5

    # --company-file is a path argument too, and the first one that is handed
    # to QuickBooks rather than opened here: the same spelling refusal, exit
    # 5, before any probe. Its existence is asked further down, after the
    # root's own refusals.
    named_company_file = None
    if args.company_file is not None:
        named_company_file, refusal = company_file_spelling(args.company_file)
        if refusal:
            print("error: %s" % refusal, file=sys.stderr)
            return 5

    # The root flags are judged on the RAW value too, before `_resolve_root`
    # abspaths them: `abspath` turns the NT prefix `\??\UNC\host\share\x`
    # into the harmless-looking local `C:\??\UNC\...`, so only the raw spelling
    # shows what was typed (it is still refused later by `unusable_root`'s
    # forbidden-character rule, but a refusal should not hang on that).
    for raw_root in (args.out, args.resume, args.reports_only):
        if raw_root and qbxml.has_non_local_prefix(raw_root):
            print("error: %s" % refuse_root(raw_root), file=sys.stderr)
            return 5

    root, problem = _resolve_root(args)
    if problem:
        print("error: %s" % problem, file=sys.stderr)
        return 2

    refusal = refuse_root(root)
    if refusal:
        print("error: %s" % refusal, file=sys.stderr)
        return 5

    # Only now may the caller's path be asked about on disk: every refused
    # spelling is already out, so no probe of ours can reach for a host.
    if args.reports_only:
        problem = reports_only_problem(root)
    elif args.resume:
        problem = None   # a checkpoint there is exactly what --resume wants
    else:
        problem = resume_problem(root)
    if problem:
        print("error: %s" % problem, file=sys.stderr)
        return 2
    # A fresh run starts in a new folder, or in an EMPTY one this account
    # owns (which then gets the owner-only DACL); anything else is refused
    # here, before the session is opened, and again by `create_root`.
    if not (args.resume or args.reports_only):
        problem = existing_root_problem(root)
        if problem:
            print("error: %s" % problem, file=sys.stderr)
            return 5

    if named_company_file:
        problem = company_file_exists_problem(named_company_file)
        if problem:
            print("error: %s" % problem, file=sys.stderr)
            return 2

    # A root that recorded the company file it was read from names it again
    # for its first open; a --company-file that disagrees is a different
    # company's data being added to this root, and is refused before the COM
    # connection.
    recorded_company = (recorded_company_file(root)
                        if args.resume or args.reports_only else None)
    if (named_company_file and recorded_company
            and company_file_key(named_company_file)
            != company_file_key(recorded_company)):
        print("error: --company-file names a different company file than "
              "the one this extract root was read from (recorded in its "
              "manifest). Another company's data must never be added to "
              "it. Drop --company-file to continue on the recorded file, or "
              "use a new --out root.", file=sys.stderr)
        return 5
    expected_company = named_company_file or recorded_company

    unusable = unusable_root(root)
    if unusable:
        print("error: %s" % unusable, file=sys.stderr)
        return 2

    mismatch = integrity_mismatch((probe or integrity_probe)())
    if mismatch:
        print("error: %s" % mismatch, file=sys.stderr)
        return 4

    # The QuickBooks background service, read and never started. Stopped
    # is the cause of every unattended open failing, so it is the
    # same class as the integrity mismatch (the environment, exit 4) and
    # refused before the first COM call; an unreadable state proceeds with
    # one line, so a host without the service is not blocked by it.
    refusal, note = qbxml.service_preflight(service)
    if refusal:
        print("error: %s" % refusal, file=sys.stderr)
        return 4
    if note:
        print(note)

    # The baseline: `--spike` as given, else the newest one counted on the
    # company file this run will open, when that file is already known
    # (--company-file, or the root's manifest). Without a known file, or when
    # a full run has no current baseline for it, the choice waits until the
    # session names the open file (below), so another company's baseline is
    # never used and a missing one is taken instead of refused.
    spike_path, spike_result = _load_spike(args, expected_company)
    counting = auto_baseline_wanted(args)
    deferred = not args.spike and (counting or not expected_company)
    slice_dates = _load_slices(args, spike_path, spike_result)

    # The baseline the pre-flight's own figures are derived from: an
    # unrestricted run whose spike result cannot be read is doomed at second
    # zero, so it says so now rather than after the record phase. The
    # pre-flight: the size of the report phase is known from the registry
    # alone, so a run that cannot fit under the cap is refused before the COM
    # connection, before one request, before a root is created (a `--only`
    # run sends no report at all, so it has nothing to weigh). The plan
    # lines are printed on every run that sends the plan, from the same
    # function the dry run uses. A deferred baseline runs the same checks
    # once it is chosen, still before anything is created.
    if not deferred:
        line = baseline_used_line(spike_path, spike_result)
        if line:
            print(line)
        code = _baseline_checks(args, root, spike_path, spike_result)
        if code is not None:
            return code
    store = Store(root)
    printer = Printer()
    holder = SessionHolder(args.qbxml or DEFAULT_QBXML, processor,
                           service=service)
    manifest = None
    print("app: %s" % app)
    try:
        with keep_awake():
            try:
                open_first_session(holder, named_company_file,
                                   recorded_company)
            except QBError as exc:
                print("error: could not talk to QuickBooks: %s" % exc,
                      file=sys.stderr)
                # The run is already failing; re-reading the service
                # names the cause when it is the one.
                cause = qbxml.service_cause_line(
                    *qbxml.service_reading(service))
                if cause:
                    print("cause: %s" % cause, file=sys.stderr)
                print("hint: %s" % (qbxml.COMPANY_FILE_OPEN_HINT
                                    if named_company_file
                                    else hint_for(exc)), file=sys.stderr)
                return qbxml.SESSION_NOT_OPENED
            try:
                # The file that was NAMED (or recorded) is the file that must
                # be open. BeginSession with a path while QuickBooks has a
                # different file open is unmeasured, so this does not rely on
                # QuickBooks refusing: whatever it opened is compared, and
                # nothing has been read yet. The path stays out of the
                # message (it is company data).
                if (expected_company and company_file_key(holder.company_file)
                        != company_file_key(expected_company)):
                    print("error: %s" % company_file_mismatch_message(
                        "--company-file" if named_company_file
                        else "this extract root's manifest"),
                        file=sys.stderr)
                    return 5
                # The company file's path is only known once the session is
                # open, so this second refusal happens here — still before
                # anything is created. check_company is explicit, so an
                # unknown path refuses instead of silently skipping.
                refusal = refuse_root(root, holder.company_file,
                                      check_company=True)
                if refusal:
                    print("error: %s" % refusal, file=sys.stderr)
                    return 5
                # Pin what the guard just accepted, so a session reopened
                # after a dead one cannot substitute another company file
                # behind the check.
                holder.accept_company_file()
                if deferred:
                    # Now the open company file is known. A full run counts
                    # it here, in this session, exactly what `ledgerferry
                    # count` does; a narrowed run uses its newest saved
                    # baseline. Either way still before anything is created.
                    if counting:
                        print("baseline: counting the company file first "
                              "(metadata only, read-only)")
                        try:
                            count_root = (root if args.resume
                                          or args.reports_only
                                          else RUN_AGAIN)
                            spike_path, spike_result = count_baseline(
                                holder, printer, args,
                                public_root=public_root, clock=clock,
                                desktop=desktop, root=count_root)
                        except CountIncomplete as exc:
                            print("error: %s" % exc, file=sys.stderr)
                            return 1
                        except CompanyFileChanged as exc:
                            print("error: %s" % _message(exc),
                                  file=sys.stderr)
                            return 1
                        except SessionEnded:
                            printer.session_lost(
                                count_root,
                                service_stopped=holder.service_stopped,
                                service_pending=holder.service_pending)
                            print("error: the session to QuickBooks was lost "
                                  "during the count, before any record was "
                                  "read", file=sys.stderr)
                            return 1
                    else:
                        spike_path, spike_result = find_baseline(
                            holder.company_file)
                        line = baseline_used_line(spike_path, spike_result)
                        if line:
                            print(line)
                    slice_dates = _load_slices(args, spike_path,
                                               spike_result)
                    code = _baseline_checks(args, root, spike_path,
                                            spike_result, counted=counting)
                    if code is not None:
                        return code
                note = None
                try:
                    if args.resume or args.reports_only:
                        # Somebody's root: never touched.
                        os.makedirs(root, exist_ok=True)
                    else:
                        # A fresh run: the leaf is created with the
                        # owner-only descriptor attached, before the first
                        # file goes into it.
                        note = create_root(root)
                except RootRefused as exc:
                    print("error: %s" % exc, file=sys.stderr)
                    return 5
                except OSError as exc:
                    print("error: cannot create %s (%s)"
                          % (root, type(exc).__name__), file=sys.stderr)
                    return 2
                if note:
                    print(note)
                extractor = Extractor(store, holder, printer, args,
                                      slice_dates, public_root,
                                      spike_result=spike_result,
                                      spike_file=spike_path, clock=clock,
                                      desktop=desktop)
                try:
                    manifest = (extractor.run_reports_only()
                                if args.reports_only else extractor.run())
                finally:
                    # The normal path stopped it in `finish()`; this is the
                    # exception path (an OSError/SchemaError mid-run), so the
                    # watcher cannot outlive the run that started it.
                    extractor.stall.stop()
            finally:
                holder.close()
    except ReadOnlyViolation as exc:
        print("error: read-only check refused a request: %s" % exc,
              file=sys.stderr)
        return 3
    except SliceLabelError as exc:
        # A label the manifest would refuse is a usage-class refusal
        # (exit 2) with one clean line, like baseline_refusal and
        # preflight_refusal. The text is our own label and key pattern, and
        # still goes through the shared redaction. It is raised where the
        # type's slices are planned, before that type's first request.
        print("error: %s" % _message(exc), file=sys.stderr)
        return 2
    except (OSError, SchemaError) as exc:
        # The MESSAGE is printed as well as the type: on a run that has read
        # a company file for hours, `error: the extract could not be written
        # (SchemaError)` is not a diagnosis. The cause -- e.g.
        # `manifest.types.Lead.slices: bad key` -- has to be on the line,
        # because the run cannot be repeated cheaply against a file that
        # cannot be re-read.
        #
        # It stays one line and free of record content, and both are
        # structural rather than hoped for:
        #   * `_message` is the same redaction every stored message goes
        #     through -- quoted spans out (QuickBooks and Python both quote
        #     names, ids and paths), whitespace collapsed to single spaces so
        #     a multi-line strerror cannot become several lines, and cut to
        #     MAX_MESSAGE_LEN;
        #   * every `SchemaError` reachable here is raised by `spike._check`
        #     or `validate_report_slice`, whose text is a schema path plus a
        #     fixed phrase. `_check` deliberately does NOT print a map key
        #     ("...: bad key"), and the keys it does put in the path are type
        #     names, slice labels and report keys that it has already matched
        #     against `_MAP_KEY_RE`; the one key it echoes is a dict key, and
        #     every dict in MANIFEST_SCHEMA is built from literals in this
        #     module;
        #   * every `OSError` reachable here comes from our own writes under
        #     the extract root (paths built from `_safe_part` components) or
        #     from the root the operator named. The reads of the company's
        #     own attachment files -- the one place a path carries a document
        #     name -- raise inside `_index_files`/`run_attachments`, which
        #     catch `OSError` per file and never reach this handler, and
        #     `spike._listdir` suppresses the walk's own errors.
        print("error: the extract could not be written (%s: %s)"
              % (type(exc).__name__, _message(exc)), file=sys.stderr)
        return 1
    print("manifest: %s (%d error entries)" % (
        store.manifest_path, len(manifest["errors"])))
    return exit_code(manifest)


if __name__ == "__main__":
    sys.exit(main())
