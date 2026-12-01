#!/usr/bin/env python3
"""Shared qbXML layer for the QuickBooks Desktop reader.

Everything that talks to QuickBooks goes through this module: the request
registry, the request builder, the read-only guard, the response parser and
the COM session. `spike.py` (counting) and the extractor on top of it import
from here, so the read-only guarantee exists once and cannot drift.

Read-only is enforced twice, independently:
  (a) requests are built only from ALLOWED_REQUESTS, which is derived from
      QUERY_REGISTRY by build_allow_list(); every name ends with QueryRq,
      asserted at import time;
  (b) Session.send() parses the outgoing XML and refuses anything that is
      not an allow-listed query, or that contains a write-type element.

Needs Python 3.11+ and pywin32 (imported lazily, only in the COM layer, so
this module imports, and the tests run, on any platform).
"""

import contextlib
import ctypes
import dataclasses
import os
import re
import time
import xml.etree.ElementTree as ET
from xml.sax.saxutils import quoteattr

# The application name OpenConnection2 registers under, i.e. the name the
# company's admin authorizes in QuickBooks. `LEDGERFERRY_APP_NAME` overrides
# it, so an organisation that already authorized an integration under another
# name reuses that authorization (`app_name()`).
APP_NAME = "LedgerFerry"
APP_NAME_ENV = "LEDGERFERRY_APP_NAME"
APP_NAME_MAX = 31
DEFAULT_QBXML = "13.0"
QBXML_VERSION_RE = re.compile(r"^\d{1,2}\.\d\Z")  # \Z, not $: see _TYPE_NAME_RE
LOCAL_QBD = 1  # OpenConnection2 connType: localQBD
FILE_OPEN_DO_NOT_CARE = 2  # BeginSession: use the file open in QuickBooks
MAX_MESSAGE_LEN = 300


# ---------------------------------------------------------------------------
# The request registry: the single source of ALLOWED_REQUESTS
# ---------------------------------------------------------------------------

# LIST_TYPES take ActiveStatus (so inactive records are included too). A type
# whose query group has no ActiveStatus sits in LIST_TYPES_WITHOUT_ACTIVE
# instead: Template, BillingRate and Lead have none (group LeadFilter, for
# one, is MaxReturned, FromModifiedDate, ToModifiedDate,
# NameFilter|NameRangeFilter -- no ActiveStatus, no OwnerID), and a type
# listed in the wrong table would either error or hide inactive rows.
LIST_TYPES = (
    "Account", "Customer", "Vendor", "Employee", "OtherName", "Item",
    "ItemInventory", "ItemInventoryAssembly", "ItemNonInventory",
    "ItemService", "ItemOtherCharge", "ItemFixedAsset", "ItemGroup",
    "ItemSubtotal", "ItemDiscount", "ItemPayment", "ItemSalesTax",
    "ItemSalesTaxGroup", "ItemSites", "Class", "StandardTerms",
    "DateDrivenTerms", "SalesTaxCode", "PriceLevel", "ShipMethod",
    "PaymentMethod", "CustomerType", "VendorType", "JobType", "SalesRep",
    "CustomerMsg", "Currency", "UnitOfMeasureSet", "InventorySite",
    "PayrollItemWage", "PayrollItemNonWage", "PayrollItem", "ToDo", "Vehicle",
    "WorkersCompCode", "Entity", "Terms",
)
# Entity and Terms: both requests are group ListQuery (qbxmlops180.xsd:
# EntityQueryRqType and TermsQueryRqType are each a single `ListQuery`
# reference), so they take ActiveStatus through ListFilter exactly like the
# list types above, and EntityQueryRq declares the iterator. Their answers are
# the union Rets (CustomerRet/VendorRet/EmployeeRet/OtherNameRet,
# StandardTermsRet/DateDrivenTermsRet) under another request, and they are
# sent for the rule every request here obeys: what QuickBooks answers to a
# request is data, and nothing is left unasked on the judgment that it
# repeats another answer.
LIST_TYPES_WITHOUT_ACTIVE = ("Template", "BillingRate", "Lead")
# PayrollItem is in LIST_TYPES (above) and not here: group ListQuery is
# choice(ListID* | FullName* | ListFilter)? -> IncludeRetElement*, and
# ListFilter is MaxReturned?, ActiveStatus?, FromModifiedDate?,
# ToModifiedDate?, choice(NameFilter | NameRangeFilter)? (qbxml180.xsd), so it
# does take ActiveStatus. It is not a union of PayrollItemWage +
# PayrollItemNonWage, which is what it looks like: see the Rs shapes quoted in
# extract.LIST_CAPABILITIES. CreditCardRefund is deliberately absent:
# CreditCardRefundQueryRq is not one of the 102 requests the qbXML 13.0 schema
# defines (QuickBooks answers it with 0x80040400, "could not parse the XML");
# customer credit-card refunds arrive as ARRefundCreditCard. Listing it in the
# allow-list would imply it is a real request.
TXN_TYPES = (
    "VehicleMileage", "Invoice", "SalesReceipt", "CreditMemo",
    "ReceivePayment", "Estimate", "SalesOrder", "Charge", "Bill",
    "VendorCredit", "BillPaymentCheck", "BillPaymentCreditCard", "Check",
    "CreditCardCharge", "CreditCardCredit", "Deposit",
    "Transfer", "JournalEntry", "ItemReceipt", "PurchaseOrder",
    "InventoryAdjustment", "BuildAssembly", "SalesTaxPaymentCheck",
    "TimeTracking", "ARRefundCreditCard", "TransferInventory",
)
# The payroll transactions are their own family, not members of TXN_TYPES.
# Their request group is PayrollTxnQuery (qbxml180.xsd), which is
#   choice(TxnID* | RefNumber* | RefNumberCaseSensitive* | PayrollTxnFilter)?
#   -> IncludeLineItems? -> IncludeRetElement*
# so it has IncludeLineItems but NO IncludeLinkedTxns and NO OwnerID, while
# every per-type transaction query in TXN_TYPES declares at least one of
# those. Putting these five in the transaction family would let the extractor
# send children the group does not declare, and QuickBooks rejects the whole
# request then -- losing the type's records with one error entry. None of the
# five declares the iterator attribute either (requestID and metaData only),
# so they are plain queries; PayrollTxnFilter's own MaxReturned is the only
# cap and paging is impossible.
#
# All five are 18.0 requests: they are absent from qbXML 13.0, so the
# extractor's parse-error fallback to 13.0 cannot read them and would record
# an error entry, which is the correct outcome and not silence.
PAYROLL_TXN_TYPES = (
    "Paycheck", "PayrollLiabilityCheck", "PayrollLiabilityAdjustment",
    "PayrollYearToDateAdjustment", "PayrollPriorPayment",
)
# Queries that are neither a list nor a transaction query: the host and
# company singletons, the cross-type TransactionQuery, the custom-field and
# preference metadata the extractor needs to map fields, the two deletion logs
# (so a re-run can see what vanished), the whole-file singletons whose query
# group carries no list filter at all, and the report queries.
#
# The singletons after ListDeleted take no MaxReturned, no ActiveStatus and no
# OwnerID -- their groups are empty or optional-only, so each one is a plain
# request (schema):
#   SalesTaxReturn, AccountTaxLineInfo, PayrollLastPeriod  empty request type
#   SalesTaxPayable                 AsOfDate?, IncludeRetElement*
#   CompanyActivity                 IncludeRetElement*
#   Form1099CategoryAccountMapping  FormType?, MappingCategory*  (both
#                                   optional, so the bare tag is valid)
#   BarCode                         BarCodeValue*  (it does declare the
#                                   iterator attribute, but its group has no
#                                   MaxReturned, so it cannot be paged)
#
# Two more, read out of the SDK's 18.0 schema (qbxml180.xsd):
#   EmployeeDefault  group EmployeeDefaultQuery = IncludeRetElement* only, so
#                    the request is the bare tag. A true singleton: its Rs
#                    carries one optional EmployeeDefaultRet and no retCount,
#                    i.e. the payroll defaults new employees inherit.
#   Alert            group AlertQuery = <OwnerID maxOccurs="unbounded"/> with
#                    the default minOccurs of 1, so OwnerID is the request's
#                    ONLY child and it is REQUIRED. This is the one type whose
#                    OwnerID is not an optional custom-field selector; see
#                    _ARGUMENT_EXTRA_TYPES below.
#
# The report families are four, not one: per qbxml130.xsd the A/R and A/P
# aging reports are NOT members of GeneralSummaryReportType (29 values,
# neither of them in it) but of AgingReportType (APAgingDetail,
# APAgingSummary, ARAgingDetail, ARAgingSummary, CollectionsReport), whose
# request is AgingReportQueryRq; the budget, payroll and job reports have
# their own request and their own type enumeration again, and
# BudgetSummaryReportQuery is the only one that requires a FiscalYear.
META_TYPES = (
    "Host", "Company", "Transaction", "DataExtDef", "Preferences",
    "TxnDeleted", "ListDeleted", "SalesTaxReturn", "AccountTaxLineInfo",
    "PayrollLastPeriod", "SalesTaxPayable", "CompanyActivity",
    "Form1099CategoryAccountMapping", "BarCode", "EmployeeDefault", "Alert",
    "ReceivePaymentToDeposit", "BillToPay", "ItemAssembliesCanBuild",
    "SalesTaxReturnLine", "DataEventRecoveryInfo", "DataEventSubscription",
    "UIEventSubscription", "UIExtensionSubscription",
    "GeneralSummaryReport",
    "GeneralDetailReport", "CustomDetailReport", "AgingReport",
    "BudgetSummaryReport", "PayrollSummaryReport", "PayrollDetailReport",
    "JobReport", "TimeReport", "CustomSummaryReport",
)
# TimeReport and CustomSummaryReport are registry entries like the other
# report families, so the report families here are the ten the schema
# defines. A time report aggregates TimeTracking rows that are also extracted
# in full, and it is still sent: what QuickBooks answers to a request is
# data, and nothing is left unasked on the judgment that it repeats another
# answer. The custom summary report needs no saved definition: group
# CustomSummaryReportQuery REQUIRES SummarizeColumnsBy and SummarizeRowsBy and
# so defines the report inline.

# The eight meta entries after Alert: every request the schema defines is
# sent. Their groups, read out of qbxml180.xsd / qbxmlops180.xsd:
#   ReceivePaymentToDeposit  IncludeRetElement* only: the bare tag.
#   BillToPay                PayeeEntityRef (REQUIRED), APAccountRef?,
#                            DueDate?, CurrencyFilter?, IncludeRetElement*.
#   ItemAssembliesCanBuild   ItemInventoryAssemblyRef and TxnDate, BOTH
#                            REQUIRED.
#   SalesTaxReturnLine       TaxAgencyVendorRef, REQUIRED and repeatable.
#   DataEventRecoveryInfo    group SubscriptionQuery = SubscriberID (REQUIRED,
#   DataEventSubscription    GUIDTYPE, pattern `0|{GUID}`). The last three
#   UIEventSubscription      are NOT members of QBXMLMsgsRq at all: they live
#   UIExtensionSubscription  in QBXMLSubscriptionMsgsRq, which the SDK sends
#                            through RequestProcessor.ProcessSubscription
#                            (SUBSCRIPTION_TYPES below).
# The required references are taken from records the same run has already
# extracted (`extract.PARAMETER_SOURCES`); SubscriberID is `0`, the one value
# of the pattern that is not another application's GUID.

# Every request this tool may ever send, by family. A new type is added here
# and nowhere else; ALLOWED_REQUESTS is derived, never hand-written.
QUERY_REGISTRY = {
    "list": LIST_TYPES,
    "list_without_active": LIST_TYPES_WITHOUT_ACTIVE,
    "transaction": TXN_TYPES,
    "payroll_transaction": PAYROLL_TXN_TYPES,
    "meta": META_TYPES,
}

# The family a type belongs to, for query_body's per-family argument check.
_FAMILY_OF = {
    name: family for family, entries in QUERY_REGISTRY.items() for name in entries
}

# Layer (b): any element of these kinds (request or response) is refused.
WRITE_TAG_RE = re.compile(r"(Add|Mod|Del|Void)(Rq|Rs)$")

# A type name, anchored with \Z and not $: $ also matches just before a
# trailing newline, so "Customer\n" would pass and derive "Customer\nQueryRq".
# Digits are allowed after the first letter because qbXML has a type whose
# name carries one: Form1099CategoryAccountMapping. Letters and digits only
# and a leading letter, so a registry entry still cannot become markup, and
# build_allow_list goes on rejecting a name that already ends in Rq/Rs or
# whose tag would not be a query.
_TYPE_NAME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9]*\Z")


def build_allow_list(registry):
    """Layer (a): derive the request allow-list from the registry.

    A registry entry is a bare qbXML type name ("Customer"); its request tag
    is always <name>QueryRq. An entry that is not a plain name, that already
    names a request, or whose tag would not be a query stops the import.
    """
    names = set()
    for family, entries in registry.items():
        for entry in entries:
            if not _TYPE_NAME_RE.match(str(entry)) or str(entry).endswith(("Rq", "Rs")):
                raise AssertionError(
                    "not a qbXML type name in registry %s: %r" % (family, entry))
            tag = entry + "QueryRq"
            if not tag.endswith("QueryRq") or WRITE_TAG_RE.search(tag):
                raise AssertionError("ALLOWED_REQUESTS entry is not a query: " + tag)
            names.add(tag)
    return frozenset(names)


ALLOWED_REQUESTS = build_allow_list(QUERY_REGISTRY)
for _name in ALLOWED_REQUESTS:
    if not _name.endswith("QueryRq"):
        raise AssertionError("ALLOWED_REQUESTS entry is not a query: " + _name)


# ---------------------------------------------------------------------------
# Errors
# ---------------------------------------------------------------------------

class QBError(Exception):
    """A QuickBooks/COM/response problem. Recorded, never fatal per step."""


class QBComError(QBError):
    def __init__(self, hresult, message):
        self.hresult = hresult
        self.message = _message(message)
        super().__init__(
            (_hex(hresult) + ": " if hresult is not None else "") + self.message
        )


class ReadOnlyViolation(Exception):
    """An outgoing request failed the read-only check. Never caught per step."""


def _hex(hresult):
    return "0x%08X" % (hresult & 0xFFFFFFFF) if isinstance(hresult, int) else "?"


def _clean(text):
    return " ".join(str(text if text is not None else "").split())[:MAX_MESSAGE_LEN]


# A quoted span, in the two spellings one can arrive in. `parse_response`
# reads `statusMessage` through ElementTree, which un-escapes `&quot;` to `"`
# before the message ever reaches `_message` -- so the escaped alternative
# below is insurance rather than a measured case, and it widens the redaction
# in the only direction that is safe: a message double-escaped by QuickBooks,
# or one assembled without a parse, would otherwise carry its quoted name
# straight through (`"[^"]*"` matches nothing in `The object &quot;X&quot; is
# invalid`). The suite pins both spellings.


#
# A message can also arrive with typographic quotes, and a regex written for
# the straight ones lets the name inside them straight into a stored or
# printed line. So a quote is a FAMILY, and any member
# of a family closes any other member of the same family:
#
#   double family  " U+201C U+201D U+201E U+201F U+FF02 and the guillemets
#                  U+00AB U+00BB U+2039 U+203A (either way round)
#   single family  ' U+2018 U+2019 U+201A U+201B U+FF07, the backtick and
#                  U+00B4
#
# Double family: lazy, so `"A" and "B"` is two spans (the schema-vocabulary
# rule below needs a 3152 message's two spans apart). Single family: the
# straight/curly single quote is also the apostrophe of "isn't" and "Bob's",
# so it opens a span only where no word character precedes it and the span
# runs to the LAST single-family quote that no word character follows
# (greedy): an apostrophe inside the name ("'O'Brien Supply'", "'Bob's
# Rock'") and a possessive plural before the end ("‘Jones’ Supply’") cannot
# end it early, at the price that two single-quoted names in one message are
# redacted as one span with their joining text. No measured QuickBooks
# message uses single quotes, so over-redaction is the safe direction.
#
# An opener with no closer (an unterminated quote, or a quote of one family
# closed by one of the other) redacts to the END of the message: a name
# cannot be told from the text after it, so the rest goes. The same holds for
# a stray closer of the double family, which is also an opener. Not covered,
# and said so in the README: a name QuickBooks writes with no quote at all,
# and a double-quoted name that itself contains a double quote.
_DOUBLE_QUOTES = "\"\u201c\u201d\u201e\u201f\uff02\u00ab\u00bb\u2039\u203a"
_SINGLE_QUOTES = "'\u2018\u2019\u201a\u201b\uff07`\u00b4"
_QUOTED_RE = re.compile(
    "[%(d)s][^%(d)s]*[%(d)s]"
    "|&quot;(?:(?!&quot;).)*&quot;"
    "|(?<!\\w)[%(s)s].*[%(s)s](?!\\w)"
    "|[%(d)s].*"
    "|&quot;.*"
    "|(?<!\\w)[%(s)s].*" % {"d": _DOUBLE_QUOTES, "s": _SINGLE_QUOTES},
    re.DOTALL)

# The two phrases Intuit's own SCHEMA errors put a name after:
#
#   3151  Cannot use the element "X" in this request.
#   3152  The enumerated value "V" may not be used in the element "E" in this
#         request.
#
# A quoted span that follows one of them, AND whose content is a name in the
# vocabulary the caller passes, is schema vocabulary rather than record
# content and is kept. Everything else stays redacted, which is why the rule
# below is NARROWED BY TWO TABLES rather than relaxed by a judgement: the
# phrase has to be one of these two, and the token has to be a name the
# vendored schema lists already define (`data/qbxml-reportcolumns.txt` and
# `data/qbxml-reporttypes.txt`).
#
# Why it matters: the element name is the ONE fact that makes a refusal
# diagnosable. Redacting it would force the R5 column probe into a blind
# bisect over every candidate column, an expensive search that can leave a
# report type with an empty accepted column set.
_NAMED_ROLES = ("element", "enumerated value")
_NAMED_ROLE_RE = re.compile(
    r"(%s)\s+\Z" % "|".join(_NAMED_ROLES), re.IGNORECASE)
# How far back the role phrase is looked for. Long enough for "enumerated
# value " and a space; short enough that an unrelated sentence cannot reach
# across a clause boundary into it.
_ROLE_LOOKBEHIND = 24


def _role_before(text, position):
    """Which schema role the quoted span at `position` follows, or None."""
    match = _NAMED_ROLE_RE.search(
        text[max(0, position - _ROLE_LOOKBEHIND):position])
    return match.group(1).lower() if match else None


def named_tokens(text, vocabulary):
    """((role, token), ...): the SCHEMA names a message quotes.

    A pair is returned only when both gates pass -- the span follows
    `element` or `enumerated value`, and the token is in `vocabulary` -- so
    this can never return a customer's name, a memo or an id. It is the
    machine-readable half of `_message(text, vocabulary)`: `QBStatus` keeps
    these and throws the message itself away, so no unredacted text is ever
    retained on the exception.
    """
    text = str(text if text is not None else "")
    out = []
    for match in _QUOTED_RE.finditer(text):
        token = match.group(0)[1:-1]
        role = _role_before(text, match.start())
        if role is not None and token in vocabulary:
            out.append((role, token))
    return tuple(out)


def _message(text, vocabulary=None):
    """A QuickBooks/COM message as stored or printed: quoted spans (where
    QuickBooks puts names, IDs, values) are replaced, then whitespace-collapsed
    and cut. Used for messages only, never for the company name.

    `vocabulary`, when given, is the set of schema names that may be KEPT
    where QuickBooks quotes one after `element` or `enumerated value` (see
    the comment above `_NAMED_ROLES`). Without it the redaction is
    unconditional, which is the default everywhere else in this tool.
    """
    text = str(text if text is not None else "")
    if not vocabulary:
        return _clean(_QUOTED_RE.sub('"<redacted>"', text))
    out, last = [], 0
    for match in _QUOTED_RE.finditer(text):
        token = match.group(0)[1:-1]
        keep = (token in vocabulary
                and _role_before(text, match.start()) is not None)
        out.append(text[last:match.start()])
        out.append(match.group(0) if keep else '"<redacted>"')
        last = match.end()
    out.append(text[last:])
    return _clean("".join(out))


def _translate(exc):
    """Wrap a pywintypes.com_error (matched by name, so no pywin32 import)."""
    if type(exc).__name__ != "com_error":
        return None
    # Method-call failures arrive as (DISP_E_EXCEPTION, "Exception occurred.",
    # (wcode, source, description, helpfile, helpctx, scode), None): the real
    # HRESULT is excepinfo[5] and the real message excepinfo[2]. Dispatch
    # failures carry the HRESULT in args[0] and no excepinfo.
    args = getattr(exc, "args", ())
    hresult = args[0] if args and isinstance(args[0], int) else None
    message = None
    excepinfo = args[2] if len(args) > 2 else None
    if isinstance(excepinfo, (tuple, list)):
        if len(excepinfo) > 5 and isinstance(excepinfo[5], int) and excepinfo[5] != 0:
            hresult = excepinfo[5]
        if len(excepinfo) > 2 and excepinfo[2]:
            message = excepinfo[2]
    if message is None and len(args) > 1:
        message = args[1]
    return QBComError(hresult, message)


def _com(fn, *args):
    try:
        return fn(*args)
    except Exception as exc:
        err = _translate(exc)
        if err is None:
            raise
        raise err from None


# Assumed from common QBFC/qbXML failures (not verified against Intuit docs).
_HINTS = [
    (0x800401F3, "QuickBooks / the QBXMLRP2 request processor is not installed "
                 "on this machine. Install QuickBooks Desktop here."),
    (0x80040408, "QuickBooks could not be started. Start QuickBooks yourself "
                 "and open the company file, then run this again. QuickBooks "
                 "and this tool must also run at the same Windows integrity "
                 "level: if QuickBooks was started 'as administrator' while "
                 "this tool runs unelevated, the request processor cannot see "
                 "the running instance, tries to start a second QuickBooks and "
                 "fails here. Close QuickBooks (and any stray instance) and "
                 "start it normally, without 'Run as administrator'."),
    (0x80040414, "A dialog is open in QuickBooks. Close it and run again."),
    (0x80040422, "QuickBooks must be in single-user mode for this application."),
    # ASSUMED (not verified against Intuit docs): authorization required.
    (0x8004041A, "This application is not authorized in QuickBooks. Edit > "
                 "Preferences > Integrated Applications > Company Preferences, "
                 "allow it (log in as Admin, single-user mode), then run again."),
]
_KEYWORD_HINTS = [
    ("authoriz", "In QuickBooks: Edit > Preferences > Integrated Applications "
                 "> Company Preferences, allow this application (log in as "
                 "Admin, single-user mode), then run again."),
    ("not allowed", "In QuickBooks: Edit > Preferences > Integrated Applications "
                    "> Company Preferences, allow this application, then run again."),
    ("permission", "In QuickBooks: Edit > Preferences > Integrated Applications "
                   "> Company Preferences, allow this application, then run again."),
    ("could not start", "Start QuickBooks yourself and open the company file, "
                        "then run this again."),
    ("not running", "Start QuickBooks yourself and open the company file, "
                    "then run this again."),
]


def hint_for(exc):
    if isinstance(exc, QBComError):
        for code, hint in _HINTS:
            if exc.hresult is not None and (exc.hresult & 0xFFFFFFFF) == code:
                return hint
        low = exc.message.lower()
        for word, hint in _KEYWORD_HINTS:
            if word in low:
                return hint
    return ("Make sure QuickBooks is open with the company file, the first "
            "run was authorized in QuickBooks, and pywin32 is installed "
            "(pip install pywin32).")


# ---------------------------------------------------------------------------
# qbXML building (query requests only)
# ---------------------------------------------------------------------------

# Anchored with \Z, not $, for the reason given at _TYPE_NAME_RE.
_ELEMENT_RE = re.compile(r"^[A-Za-z]+\Z")
# qbXML's own PaidStatus enumeration; anything else is a coding error.
PAID_STATUSES = frozenset({"All", "PaidOnly", "NotPaidOnly"})
# qbXML's own DoneStatus enumeration (element DoneStatus, qbxml180.xsd).
DONE_STATUSES = frozenset({"NotDoneOnly", "DoneOnly", "All"})

# The three children only one type each declares (qbxml180.xsd). They are not
# families, so they live here and both tools read them from one place.
#
#   DoneStatus          group ToDoListFilter, right after the inlined
#                       ListFilter group, i.e. after the name/date filters and
#                       before IncludeRetElement. Its global element
#                       declaration has `default="NotDoneOnly"`, enumeration
#                       NotDoneOnly | DoneOnly | All, and Intuit's own
#                       qbxmlops180.xml says `NotDoneOnly [DEFAULT]`. So
#                       OMITTING IT DROPS EVERY COMPLETED TO-DO, exactly the
#                       way omitting ActiveStatus drops every inactive row.
#                       Both tools send All; see extract.LIST_CAPABILITIES and
#                       spike.count_body.
#   IncludeListMetaData group HostQuery = IncludeListMetaData?,
#                       IncludeRetElement*. It is not a flag but a wrapper
#                       with one REQUIRED child, IncludeMaxCapacity
#                       (BOOLTYPE), and it is what makes HostRet carry its
#                       optional ListMetaData block -- the per-list
#                       MaxCapacity of 19 lists. Without it that block is
#                       absent from the response.
#   IncludeComponentLineItems
#                       group BuildAssemblyQuery. BuildAssembly is the one
#                       transaction query that does NOT declare
#                       IncludeLineItems: its lines are
#                       ComponentItemLineRet, and this is the child that asks
#                       for them. Omitting it loses the components of every
#                       build -- the records, not just a field.
DONE_STATUS_TYPES = frozenset({"ToDo"})
LIST_META_DATA_TYPES = frozenset({"Host"})
COMPONENT_LINE_ITEM_TYPES = frozenset({"BuildAssembly"})
# OwnerID selects the custom-field set: "0" is the public one, and an
# integrated application's private set sits under that application's GUID.
# The pattern is the schema's own GUIDTYPE (qbxmltypes180.xsd:
# `0|(\{[0-9a-fA-F]{8}(\-([0-9a-fA-F]{4})){3}\-[0-9a-fA-F]{12}\})`),
# anchored, so nothing a caller passes can become markup and a value
# QuickBooks would reject as malformed never leaves this process. Every owner
# the extracted DataExtDef records name is allowed, not only the public `0`.
GUID_RE = re.compile(
    r"\A(?:0|\{[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}\})\Z")
_OWNER_ID_RE = GUID_RE
# The four requests whose only child is the required SubscriberID (group
# SubscriptionQuery, qbxmlops180.xsd), and the three of them that are members
# of QBXMLSubscriptionMsgsRq rather than QBXMLMsgsRq. A subscription message
# has no onError attribute (the element declares none) and is sent with
# RequestProcessor.ProcessSubscription, which takes no session ticket -- the
# SDK's own sample (QBSDK18.0/samples/qbdt/c-sharp/qbXML/
# SubscribeAndHandleQBEvent_vs15) sends exactly that envelope that way.
SUBSCRIBER_ID_TYPES = frozenset({
    "DataEventRecoveryInfo", "DataEventSubscription", "UIEventSubscription",
    "UIExtensionSubscription"})
SUBSCRIPTION_TYPES = frozenset({
    "DataEventSubscription", "UIEventSubscription", "UIExtensionSubscription"})
SUBSCRIPTION_REQUESTS = frozenset(name + "QueryRq"
                                  for name in SUBSCRIPTION_TYPES)

# Which registry family may carry which optional child, per the qbXML schema
# (groups ListFilter, TxnFilter, InvoiceQuery, TransactionQuery, and -- from
# the SDK's 18.0 schema -- PayrollTxnQuery and AlertQuery):
#   ActiveStatus      list queries only (it lives in ListFilter). The
#                     list_without_active family exists precisely because
#                     Template, BillingRate and Lead have none, and the
#                     transaction and meta families have none either.
#   PaidStatus        the per-type transaction queries only (InvoiceFilter /
#                     InvoiceQuery). The cross-type TransactionQuery has no
#                     such slot, and neither has any list query; group
#                     PayrollTxnQuery has none either.
#   IncludeLineItems  the per-type transaction queries AND the payroll
#                     transaction family: group PayrollTxnQuery declares
#                     <IncludeLineItems minOccurs="0"/>, and every one of its
#                     five Rets carries a *LineRet, so the line items are
#                     real records that would be lost without it.
#   IncludeLinkedTxns the per-type transaction queries only. Group
#                     PayrollTxnQuery does NOT declare it, which is the whole
#                     reason the payroll transactions are their own family:
#                     in the "transaction" family the per-target flag could
#                     ask for a child the group does not have, and QuickBooks
#                     rejects the entire request then.
#   OwnerID           the list and transaction families, plus DataExtDefQuery,
#                     whose group is choice(OwnerID* | AssignToObject*). NOT
#                     the list_without_active family: per qbxml130.xsd, group
#                     TemplateQuery is IncludeRetElement* only, group
#                     BillingRateQuery is choice(ListID* | FullName* |
#                     BillingRateFilter) -> IncludeRetElement*, and group
#                     LeadListQuery is choice(ListID* | Name* | LeadListFilter)
#                     -> IncludeRetElement*. None of the three takes OwnerID,
#                     so sending one would make QuickBooks reject the whole
#                     request and lose those records silently. Being in the
#                     "list" family only *permits* OwnerID; whether a request
#                     really carries it is the per-target flag in extract.py
#                     (ItemSites, Vehicle, WorkersCompCode and PayrollItem
#                     have none). NOT the payroll_transaction family either:
#                     group PayrollTxnQuery declares no OwnerID.
#                     Alert is the asymmetry, and it is in
#                     _ARGUMENT_EXTRA_TYPES rather than in a family: for
#                     every other type OwnerID is an OPTIONAL child that asks
#                     for the custom fields alongside the record, while group
#                     AlertQuery is <OwnerID maxOccurs="unbounded"/> with the
#                     default minOccurs of 1 -- there OwnerID is the
#                     request's only content and it is required, so an
#                     AlertQueryRq without it is invalid.
# MaxReturned is deliberately NOT restricted here, although TemplateQuery
# takes none: spike.py's count_body probes every type with MaxReturned 1 and
# relies on the rejection to fall back to the ID-only query (that is how
# Template is counted). This is a decision, not an oversight.
#   DoneStatus, IncludeListMetaData, IncludeComponentLineItems
#                     one type each, so they are no family at all: see
#                     DONE_STATUS_TYPES / LIST_META_DATA_TYPES /
#                     COMPONENT_LINE_ITEM_TYPES above and the entries in
#                     _ARGUMENT_EXTRA_TYPES below.
_ARGUMENT_FAMILIES = {
    "active_all": frozenset({"list"}),
    "paid_status": frozenset({"transaction"}),
    "include_line_items": frozenset({"transaction", "payroll_transaction"}),
    "include_linked_txns": frozenset({"transaction"}),
    "owner_id": frozenset({"list", "transaction"}),
    # No family declares these three; every carrier is an extra type.
    "done_status": frozenset(),
    "include_list_meta_data": frozenset(),
    "include_component_line_items": frozenset(),
    "subscriber_id": frozenset(),
}
# Types outside those families that still carry the child.
#   Company is here for the ordinary reason, not an asymmetry: group
#   CompanyQuery is IncludeRetElement* then OwnerID*, identical in
#   qbxml130.xsd and qbxml180.xsd, so OwnerID 0 asks for the company
#   record's own custom fields exactly as it does for a list type.
_ARGUMENT_EXTRA_TYPES = {
    "owner_id": frozenset({"DataExtDef", "Alert", "Company"}),
    "done_status": DONE_STATUS_TYPES,
    "include_list_meta_data": LIST_META_DATA_TYPES,
    "include_component_line_items": COMPONENT_LINE_ITEM_TYPES,
    "subscriber_id": SUBSCRIBER_ID_TYPES,
}


def envelope(qbxml, body):
    if not QBXML_VERSION_RE.match(qbxml):
        raise ValueError("bad qbXML version")
    return (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<?qbxml version="%s"?>'
        '<QBXML><QBXMLMsgsRq onError="continueOnError">%s</QBXMLMsgsRq></QBXML>'
        % (qbxml, body)
    )


def subscription_envelope(qbxml, body):
    """A QBXMLSubscriptionMsgsRq message: the container the three
    subscription queries are members of. No onError attribute, because the
    element declares none (qbxmlops180.xsd)."""
    if not QBXML_VERSION_RE.match(qbxml):
        raise ValueError("bad qbXML version")
    return (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<?qbxml version="%s"?>'
        '<QBXML><QBXMLSubscriptionMsgsRq>%s</QBXMLSubscriptionMsgsRq></QBXML>'
        % (qbxml, body)
    )


def envelope_for(name, qbxml, body):
    """The envelope a request of type `name` belongs in."""
    if name in SUBSCRIPTION_TYPES:
        return subscription_envelope(qbxml, body)
    return envelope(qbxml, body)


def _check_family(name, requested):
    """Refuse an argument the type's family cannot carry.

    `requested` is (argument name, was it asked for) pairs; an argument left
    at its default (None, or False for a flag) is never checked, because it
    emits nothing. Raises ValueError naming the argument and the family, never
    the value.
    """
    family = _FAMILY_OF.get(name)
    for argument, asked in requested:
        if not asked:
            continue
        if family in _ARGUMENT_FAMILIES[argument]:
            continue
        if name in _ARGUMENT_EXTRA_TYPES.get(argument, ()):
            continue
        raise ValueError(
            "%s is not a child of %sQueryRq (registry family %s)"
            % (argument, name, family))


def query_body(name, *, iterator=None, iterator_id=None, max_returned=None,
               active_all=False, filters="", done_status=None,
               paid_status=None, include_list_meta_data=False,
               include_line_items=False, include_component_line_items=False,
               include_linked_txns=False, include=(), owner_id=None,
               subscriber_id=None):
    """One <NameQueryRq>. Child order follows the qbXML schema sequence:
    MaxReturned, ActiveStatus, filters, DoneStatus, PaidStatus,
    IncludeListMetaData, IncludeLineItems, IncludeComponentLineItems,
    IncludeLinkedTxns, IncludeRetElement, OwnerID. QuickBooks rejects a
    request whose children are out of order, so this order is the contract.

    The three children DoneStatus, IncludeListMetaData and
    IncludeComponentLineItems each have exactly one carrier, and the order
    above is the one their own group declares (qbxml180.xsd): DoneStatus
    closes group ToDoListFilter, after the
    name/date filters that go into `filters` and before IncludeRetElement;
    IncludeListMetaData opens group HostQuery; IncludeComponentLineItems sits
    where IncludeLineItems sits in every other transaction group. No type
    declares two of them, so the relative order between them is never
    exercised -- but it is still written down once, and the XSD gate
    validates every emitted shape.

    `owner_id` is one owner or a sequence of them: every group that declares
    OwnerID declares it `maxOccurs="unbounded"`, so all the owners the
    extracted DataExtDef records name go out in ONE request, in the order
    given. `subscriber_id` is the one child of group SubscriptionQuery.
    """
    tag = name + "QueryRq"
    if tag not in ALLOWED_REQUESTS:
        raise ValueError("not an allowed request: " + tag)
    _check_family(name, (
        ("active_all", bool(active_all)),
        ("done_status", done_status is not None),
        ("paid_status", paid_status is not None),
        ("include_list_meta_data", bool(include_list_meta_data)),
        ("include_line_items", bool(include_line_items)),
        ("include_component_line_items", bool(include_component_line_items)),
        ("include_linked_txns", bool(include_linked_txns)),
        ("owner_id", owner_id is not None),
        ("subscriber_id", subscriber_id is not None),
    ))
    if done_status is not None and done_status not in DONE_STATUSES:
        raise ValueError("bad DoneStatus")
    if paid_status is not None and paid_status not in PAID_STATUSES:
        raise ValueError("bad PaidStatus")
    owners = ()
    if owner_id is not None:
        owners = ((owner_id,) if isinstance(owner_id, (str, int))
                  else tuple(owner_id))
        owners = tuple(str(owner) for owner in owners)
        if not owners or not all(_OWNER_ID_RE.match(o) for o in owners):
            raise ValueError("bad OwnerID")
    if subscriber_id is not None:
        subscriber_id = str(subscriber_id)
        if not GUID_RE.match(subscriber_id):
            raise ValueError("bad SubscriberID")
    attrs = ""
    if iterator:
        attrs += " iterator=" + quoteattr(iterator)
    if iterator_id is not None:
        attrs += " iteratorID=" + quoteattr(iterator_id)
    parts = []
    if max_returned is not None:
        parts.append("<MaxReturned>%d</MaxReturned>" % int(max_returned))
    if active_all:
        parts.append("<ActiveStatus>All</ActiveStatus>")
    parts.append(filters)
    if done_status is not None:
        parts.append("<DoneStatus>%s</DoneStatus>" % done_status)
    if paid_status is not None:
        parts.append("<PaidStatus>%s</PaidStatus>" % paid_status)
    if include_list_meta_data:
        # A wrapper, not a flag: IncludeMaxCapacity is its one required child.
        parts.append("<IncludeListMetaData>"
                     "<IncludeMaxCapacity>1</IncludeMaxCapacity>"
                     "</IncludeListMetaData>")
    if include_line_items:
        parts.append("<IncludeLineItems>1</IncludeLineItems>")
    if include_component_line_items:
        parts.append(
            "<IncludeComponentLineItems>1</IncludeComponentLineItems>")
    if include_linked_txns:
        parts.append("<IncludeLinkedTxns>1</IncludeLinkedTxns>")
    for element in include:
        if not _ELEMENT_RE.match(element):
            raise ValueError("bad element name")
        parts.append("<IncludeRetElement>%s</IncludeRetElement>" % element)
    for owner in owners:
        parts.append("<OwnerID>%s</OwnerID>" % owner)
    if subscriber_id is not None:
        parts.append("<SubscriberID>%s</SubscriberID>" % subscriber_id)
    inner = "".join(parts)
    return "<%s%s>%s</%s>" % (tag, attrs, inner, tag) if inner else "<%s%s/>" % (tag, attrs)


# ---------------------------------------------------------------------------
# Sending (layer b) and parsing
# ---------------------------------------------------------------------------

def validate_outgoing(xml):
    """Raise ReadOnlyViolation unless xml is a QBXML message made only of
    allow-listed *QueryRq requests, with continueOnError."""
    if "<!" in xml:
        raise ReadOnlyViolation("DTD/CDATA/comment markup is not allowed")
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        raise ReadOnlyViolation("outgoing XML is not well-formed") from None
    for element in root.iter():
        if WRITE_TAG_RE.search(element.tag):
            raise ReadOnlyViolation("write-type element refused: " + element.tag)
    if root.tag != "QBXML" or len(root) != 1 or root[0].tag != "QBXMLMsgsRq":
        raise ReadOnlyViolation("not a QBXML/QBXMLMsgsRq message")
    msgs = root[0]
    if msgs.get("onError") != "continueOnError":
        raise ReadOnlyViolation("onError must be continueOnError")
    if len(msgs) == 0:
        raise ReadOnlyViolation("no request in message")
    for child in msgs:
        if not child.tag.endswith("QueryRq") or child.tag not in ALLOWED_REQUESTS:
            raise ReadOnlyViolation("request not allowed: " + child.tag)


def validate_outgoing_subscription(xml):
    """Raise ReadOnlyViolation unless xml is a QBXMLSubscriptionMsgsRq
    message made only of allow-listed subscription *QueryRq requests.

    The subscription container is where the SDK's subscription-adding and
    subscription-deleting requests live too, so this guard is narrower than
    `validate_outgoing`, not wider: the same DTD, write-tag and
    shape checks, and every request must be one of SUBSCRIPTION_REQUESTS --
    a query, in the allow-list, and a member of this container. It is a
    second gate beside `validate_outgoing`, which is unchanged and still
    refuses this container.
    """
    if "<!" in xml:
        raise ReadOnlyViolation("DTD/CDATA/comment markup is not allowed")
    try:
        root = ET.fromstring(xml)
    except ET.ParseError:
        raise ReadOnlyViolation("outgoing XML is not well-formed") from None
    for element in root.iter():
        if WRITE_TAG_RE.search(element.tag):
            raise ReadOnlyViolation("write-type element refused: " + element.tag)
    if (root.tag != "QBXML" or len(root) != 1
            or root[0].tag != "QBXMLSubscriptionMsgsRq"):
        raise ReadOnlyViolation("not a QBXML/QBXMLSubscriptionMsgsRq message")
    msgs = root[0]
    if len(msgs) == 0:
        raise ReadOnlyViolation("no request in message")
    for child in msgs:
        if (not child.tag.endswith("QueryRq")
                or child.tag not in ALLOWED_REQUESTS
                or child.tag not in SUBSCRIPTION_REQUESTS):
            raise ReadOnlyViolation("request not allowed: " + child.tag)


def validate_outgoing_any(xml):
    """The guard a message's own container calls for: the subscription guard
    for a QBXMLSubscriptionMsgsRq message, `validate_outgoing` for anything
    else (which refuses whatever is not a QBXMLMsgsRq message). For the dry
    run and the suite, which print and check both kinds; the two send paths
    each call their own guard directly."""
    if "<QBXMLSubscriptionMsgsRq>" in xml:
        validate_outgoing_subscription(xml)
    else:
        validate_outgoing(xml)


@dataclasses.dataclass
class Rs:
    status_code: object
    severity: object
    message: str
    iterator_id: object
    remaining: object
    rets: list


def _int_or_none(value):
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def parse_response(text, rs_tag, vocabulary=None):
    """One `*Rs` element, as a `Rs`.

    `vocabulary` is handed to `_message` for the status message: this
    function redacts before `QBStatus` is even constructed, so a caller that
    wants the name QuickBooks quoted must pass it here. Without it the
    redaction is unconditional, which is what `spike.py` and the record
    paths get.
    """
    if "<!DOCTYPE" in text or "<!ENTITY" in text:
        raise QBError("response contains a DTD")
    try:
        root = ET.fromstring(text)
    except ET.ParseError:
        raise QBError("response is not well-formed XML") from None
    msgs = root.find("QBXMLMsgsRs")
    if msgs is None:
        # A subscription query's answer (ProcessSubscription).
        msgs = root.find("QBXMLSubscriptionMsgsRs")
    element = None
    if msgs is not None:
        element = next((c for c in msgs if c.tag == rs_tag), None)
    if element is None:
        raise QBError("no %s in response" % rs_tag)
    return Rs(
        status_code=_int_or_none(element.get("statusCode")),
        severity=_clean(element.get("statusSeverity")) or None,
        message=_message(element.get("statusMessage"), vocabulary),
        iterator_id=element.get("iteratorID"),
        remaining=_int_or_none(element.get("iteratorRemainingCount")),
        rets=[c for c in element if c.tag.endswith("Ret")],
    )


class Session:
    """An open QuickBooks session. The processor is injectable."""

    def __init__(self, processor, ticket, qbxml=DEFAULT_QBXML):
        self._processor = processor
        self._ticket = ticket
        self.qbxml = qbxml

    def send(self, xml):
        validate_outgoing(xml)
        return _com(self._processor.ProcessRequest, self._ticket, xml)

    def send_subscription(self, xml):
        """A subscription query, through ProcessSubscription. Its own guard,
        narrower than send()'s (see validate_outgoing_subscription); the
        method takes no ticket, exactly as the SDK declares it."""
        validate_outgoing_subscription(xml)
        return _com(self._processor.ProcessSubscription, xml)

    def send_for(self, name, xml):
        """send() or send_subscription(), by the container `name` belongs in
        (`envelope_for` builds the matching envelope)."""
        if name in SUBSCRIPTION_TYPES:
            return self.send_subscription(xml)
        return self.send(xml)

    def stop_iterator(self, name, iterator_id):
        """Close an open iterator (a query; passes the guard). Errors ignored."""
        if not iterator_id:
            return
        try:
            self.send(envelope(self.qbxml, query_body(
                name, iterator="Stop", iterator_id=iterator_id)))
        except QBError:
            pass

    def call(self, body, rs_tag):
        return parse_response(self.send(envelope(self.qbxml, body)), rs_tag)


def app_name_problem(value):
    """Why `value` cannot be the application name, or None: 1-31 printable
    characters, no control character, no leading or trailing space."""
    if not isinstance(value, str) or not value:
        return "it is empty"
    if len(value) > APP_NAME_MAX:
        return "it is longer than %d characters" % APP_NAME_MAX
    if not value.isprintable():
        return "it contains a control or non-printable character"
    if value != value.strip():
        return "it starts or ends with a space"
    return None


def app_name(environ=None):
    """(name, refusal): the name OpenConnection2 is given -- `APP_NAME`, or
    `LEDGERFERRY_APP_NAME` when that is set and not empty -- and, when the
    override is unusable, the one-line refusal to print instead (the name is
    then None). The refused value is never echoed: it may hold anything."""
    environ = os.environ if environ is None else environ
    value = environ.get(APP_NAME_ENV)
    if value is None or value == "":
        return APP_NAME, None
    problem = app_name_problem(value)
    if problem:
        return None, ("%s is not a usable application name (%s); set it to "
                      "1-%d printable characters, or unset it to use %s"
                      % (APP_NAME_ENV, problem, APP_NAME_MAX, APP_NAME))
    return value, None


def _create_processor():
    """The only place pywin32 is imported."""
    try:
        import win32com.client
    except ImportError:
        raise QBError("pywin32 is not installed (pip install pywin32)") from None
    return _com(win32com.client.Dispatch, "QBXMLRP2.RequestProcessor")


# ---------------------------------------------------------------------------
# Path spelling, shared by both tools
# ---------------------------------------------------------------------------

_LOCAL_DRIVE_RE = re.compile(r"^[A-Za-z]:\Z")


def resolve_path(path):
    """A path in one canonical form, for comparison.

    `os.path.realpath` of a path whose last components do not exist yet
    leaves the whole string alone — including a junction in the middle of it
    — so the longest existing ancestor is resolved and the rest appended.
    That one step collapses the forms a lexical check misses: a junction or
    symlink (resolved), an 8.3 short name (`DEVELO~1` -> `Developer`), the
    wrong case, forward slashes, `.`/`..` and a `\\\\.\\C:` device path.
    `\\\\?\\C:\\…` and `\\\\host\\share\\…` survive as themselves on purpose:
    is_local_path refuses them outright instead — and it refuses every
    `\\\\…` spelling, `\\\\.\\C:\\…` included, on the spelling alone and
    before this function is called, so an extract root that reaches here is
    already a plain local path. The collapse stays because the other callers
    (is_inside, root_inside_repo) pass paths of their own.
    """
    path = os.path.abspath(path)
    head, tail = path, []
    while not os.path.exists(head):
        parent = os.path.dirname(head)
        if parent == head:
            return os.path.normcase(os.path.realpath(path))
        tail.append(os.path.basename(head))
        head = parent
    resolved = os.path.realpath(head)
    if tail:
        resolved = os.path.join(resolved, *reversed(tail))
    return os.path.normcase(resolved)


def has_non_local_prefix(path):
    """True when the RAW value starts with two separators (`\\\\host\\…`,
    `//host/…`, `\\\\?\\…`, `\\\\.\\…`, either slash, mixed too) or with the
    NT object prefix `\\??\\`. Lexical only: no filesystem call.

    It looks at the value as typed, before `abspath`, because `abspath`
    rewrites the NT prefix into a harmless-looking local path
    (`\\??\\UNC\\host\\share\\o.json` becomes `C:\\??\\UNC\\…`) while a raw
    `open()` of the original string goes to the kernel verbatim as an NT
    path, i.e. to the SMB client. Every caller today works on the `abspath`
    form, so this closes the gap for a caller that does not.
    """
    head = str(path if path is not None else "")[:4].replace("/", "\\")
    return head.startswith("\\\\") or head.startswith("\\??\\")


def is_local_path(path):
    """True only for a plain local drive-letter path (`X:\\…`).

    Every other absolute form — the `\\\\?\\` device namespace, a UNC share
    such as `\\\\localhost\\C$\\…`, a volume GUID path — is refused rather
    than normalised, because each of them can name a directory inside this
    repository (or the company file's folder) in a spelling the comparison
    below would not recognise.

    What the check rests on is that `splitdrive` does not report a plain
    `X:` drive for those forms, so `_LOCAL_DRIVE_RE` does not match. It is
    deliberately not written as "the prefix survives": on Python 3.12 the
    drive component comes back *with* the prefix
    (`\\\\?\\c:`, `\\\\localhost\\c$`) for a missing tail, an existing tail
    and the root alike, and other Python builds can report an empty drive
    instead. Either way it is not `X:`, which is the
    only thing this function promises — and the test pins the refusal, not
    the spelling of the drive.

    The refused forms are recognised on their spelling alone, before any
    filesystem call: `resolve_path` probes with `os.path.exists`, and
    `os.path.exists` on `\\\\host\\share\\…` makes the Windows SMB client
    reach out to `host` (an outbound connection and an NTLM handshake) for a
    path this function is about to refuse anyway. On Python 3.12:
    every refused form starts with two separators once `abspath` has run
    (`\\\\?\\C:\\…`, `\\\\.\\C:\\…`, `\\\\host\\share\\…`,
    `\\\\?\\Volume{…}\\…`, and `//host/share/…` normalised), and no plain
    `X:\\…` path does.
    """
    if has_non_local_prefix(path):
        return False
    absolute = os.path.abspath(path)
    if absolute.startswith(("\\\\", "//")):
        return False
    drive, _rest = os.path.splitdrive(resolve_path(absolute))
    return bool(_LOCAL_DRIVE_RE.match(drive))


def company_file_key(company_file):
    """One comparable form of a company file path, or "" for an unknown.

    `abspath("")` is the working directory, so an empty or whitespace-only
    answer must not become a path: it answers "" and compares equal to no
    accepted file, which is what makes an unknown a refusal below.
    """
    text = str(company_file or "").strip()
    return os.path.normcase(os.path.abspath(text)) if text else ""


# The two exit codes a --company-file refusal uses, in both tools. They follow
# the convention the path flags already have: 5 is a refusal of the path's
# SPELLING (the same exit `--out` and `--spike` use), 2 is a usage problem
# (the named file is not there, like a missing --resume directory).
COMPANY_FILE_REFUSED = 5
COMPANY_FILE_MISSING = 2
# The environment is not fit to connect (the extractor's integrity-level
# refusal, and a stopped QBCFMonitorService in both tools): nothing was sent.
ENVIRONMENT_REFUSED = 4
# The extractor could not open its first session with QuickBooks (the
# BeginSession of the run's first open failed): nothing was read and no
# extract root was created. Its own code, so a caller (the window) can tell
# "could not connect" apart from "finished, but something did not match".
SESSION_NOT_OPENED = 6

_COMPANY_FILE_SPELLING_RE = re.compile(r"^[A-Za-z]:[\\/]")


def company_file_spelling(path):
    """(path to hand BeginSession, None) or (None, refusal message).

    `--company-file` and a company path read back from a manifest go through
    here. The spelling is judged first and alone, before any filesystem call
    (the rule `is_local_path` states): a `\\\\host\\share\\x.QBW` handed to
    `os.path.isfile` makes the Windows SMB client authenticate to `host`.

    Only a plain, drive-qualified, absolute `X:\\...` or `X:/...` path passes.
    A relative path is refused as well, because BeginSession would receive
    it as typed and QuickBooks resolves it against ITS OWN working
    directory, not ours; a drive-relative `C:a.QBW` and a rooted `\\a.QBW`
    are the same trap. The returned spelling is `normpath`'d, so a forward
    slash (what a shell that rewrites backslashes needs)
    reaches QuickBooks as the backslash path it understands.
    """
    text = str(path or "")
    if (not _COMPANY_FILE_SPELLING_RE.match(text)
            or not is_local_path(text)):
        return None, (
            "--company-file \"%s\" is not a plain absolute local path "
            "(X:\\folder\\file.QBW or "
            "X:/folder/file.QBW). A relative path, a device path "
            "(\\\\?\\...), a UNC share (\\\\host\\share\\...) and a volume GUID "
            "path are refused on their spelling alone, before the "
            "filesystem or QuickBooks is asked anything. In a shell that "
            "rewrites backslashes pass the path with forward slashes."
            % text)
    return os.path.normpath(text), None


def company_file_exists_problem(path):
    """Why a spelling-accepted `--company-file` cannot be used, or None.

    A probe, so it comes after every spelling refusal. QuickBooks would
    answer a missing file with its own BeginSession error after the
    connection was opened; this says so before the COM connection, and says
    that nothing was sent.
    """
    if not os.path.isfile(path):
        return ("%s is not an existing file, so nothing was sent to "
                "QuickBooks. --company-file names the company file "
                "(.QBW) to open; check the path." % path)
    return None


# ---------------------------------------------------------------------------
# The QuickBooks background service, read and never changed
# ---------------------------------------------------------------------------
#
# Once the Windows service QBCFMonitorService has stopped (for example after
# a crash, event 7034), every SDK open fails after minutes -- "Could not
# start QuickBooks." 0x80040408 or "Unable to open the company file."
# 0x8004050e -- because QuickBooks asks for an elevation that nobody grants
# in an unattended run. An unelevated process can READ a service's state
# (OpenSCManager with SC_MANAGER_CONNECT, OpenService with
# SERVICE_QUERY_STATUS, QueryServiceStatus); it cannot start it (`sc start`
# is denied).
# So this layer only reads: it never opens a service for any other access, and
# nothing here starts, stops or reconfigures one.

QBCF_SERVICE = "QBCFMonitorService"
SERVICE_RUNNING = "running"
SERVICE_STOPPED = "stopped"     # STOPPED or PAUSED
SERVICE_PENDING = "pending"     # still starting/stopping/... after the wait
SERVICE_UNKNOWN = "unknown"     # absent, access denied, not Windows, any error
SERVICE_STATES = (SERVICE_RUNNING, SERVICE_STOPPED, SERVICE_PENDING,
                  SERVICE_UNKNOWN)
# A pending state is read again, this often and this long, and the final
# state decides (right after boot QBCFMonitorService is START_PENDING for
# seconds). Read at call time, so a suite can narrow them.
SERVICE_PENDING_INTERVAL = 1.0
SERVICE_PENDING_WAIT = 15.0
_PENDING_WORDS = {2: "starting", 3: "stopping", 5: "continuing",
                  6: "pausing"}
PENDING_WORDS = tuple(_PENDING_WORDS.values())

_SC_MANAGER_CONNECT = 0x0001
_SERVICE_QUERY_STATUS = 0x0004
# winsvc.h: STOPPED 1, START_PENDING 2, STOP_PENDING 3, RUNNING 4,
# CONTINUE_PENDING 5, PAUSE_PENDING 6, PAUSED 7.
_WIN_SERVICE_STATES = frozenset(range(1, 8))
_WIN_SERVICE_RUNNING = 4


class _ServiceStatus(ctypes.Structure):
    _fields_ = [(name, ctypes.c_ulong) for name in (
        "dwServiceType", "dwCurrentState", "dwControlsAccepted",
        "dwWin32ExitCode", "dwServiceSpecificExitCode", "dwCheckPoint",
        "dwWaitHint")]


def query_service_state(name=QBCF_SERVICE):
    """The service's `dwCurrentState` (1..7), read through the service
    control manager with the two query-only access rights. Raises OSError for
    anything else -- an absent service, access denied, a platform without a
    service manager -- and the caller turns every raise into "unknown"."""
    try:
        advapi32 = ctypes.WinDLL("advapi32", use_last_error=True)
    except (AttributeError, OSError) as exc:
        raise OSError("no Windows service manager here") from exc
    handle = ctypes.c_void_p
    advapi32.OpenSCManagerW.restype = handle
    advapi32.OpenSCManagerW.argtypes = [ctypes.c_wchar_p, ctypes.c_wchar_p,
                                        ctypes.c_ulong]
    advapi32.OpenServiceW.restype = handle
    advapi32.OpenServiceW.argtypes = [handle, ctypes.c_wchar_p, ctypes.c_ulong]
    advapi32.QueryServiceStatus.restype = ctypes.c_int
    advapi32.QueryServiceStatus.argtypes = [handle,
                                            ctypes.POINTER(_ServiceStatus)]
    advapi32.CloseServiceHandle.restype = ctypes.c_int
    advapi32.CloseServiceHandle.argtypes = [handle]
    manager = advapi32.OpenSCManagerW(None, None, _SC_MANAGER_CONNECT)
    if not manager:
        raise OSError("OpenSCManager failed (error %d)"
                      % ctypes.get_last_error())
    try:
        service = advapi32.OpenServiceW(manager, name, _SERVICE_QUERY_STATUS)
        if not service:
            raise OSError("OpenService failed (error %d)"
                          % ctypes.get_last_error())
        try:
            status = _ServiceStatus()
            if not advapi32.QueryServiceStatus(service, ctypes.byref(status)):
                raise OSError("QueryServiceStatus failed (error %d)"
                              % ctypes.get_last_error())
            return int(status.dwCurrentState)
        finally:
            advapi32.CloseServiceHandle(service)
    finally:
        advapi32.CloseServiceHandle(manager)


def _service_sleep(seconds):
    """The one place the pending wait sleeps. Looked up at call time, so the
    suite replaces it and never sleeps for real."""
    time.sleep(seconds)


def service_reading(reader=None, sleep=None):
    """(state, pending word) for QBCFMonitorService.

    `state` is `running`, `stopped`, `pending` or `unknown`; the word is
    `starting`, `stopping`, `continuing` or `pausing` for `pending`, else None.

    `reader` is a no-argument callable returning the Windows state number --
    the test seam, like `processor` beside `open_session`; None reads the real
    service manager (`query_service_state`, looked up at call time). Anything
    that is not a state number -- an exception of any kind, a value outside
    1..7, a bool -- is `unknown`, never `stopped`: a host without the service
    must not be refused for it. STOPPED and PAUSED are `stopped`.

    A PENDING state (2 start, 3 stop, 5 continue, 6 pause) is a service on
    its way somewhere: right after boot QBCFMonitorService is START_PENDING
    for seconds. It is read again every `SERVICE_PENDING_INTERVAL` seconds
    for up to `SERVICE_PENDING_WAIT` and the final state decides; one still
    pending at the end is `pending`, which is not the same as `stopped`.
    `sleep` is a test seam for the waiting.
    """
    read = (reader if reader is not None
            else (lambda: query_service_state(QBCF_SERVICE)))
    waits = max(int(SERVICE_PENDING_WAIT / SERVICE_PENDING_INTERVAL), 0)
    waited = 0
    while True:
        try:
            code = read()
        except Exception:
            return SERVICE_UNKNOWN, None
        if isinstance(code, bool) or not isinstance(code, int):
            return SERVICE_UNKNOWN, None
        if code not in _WIN_SERVICE_STATES:
            return SERVICE_UNKNOWN, None
        if code not in _PENDING_WORDS:
            return (SERVICE_RUNNING if code == _WIN_SERVICE_RUNNING
                    else SERVICE_STOPPED), None
        if waited >= waits:
            return SERVICE_PENDING, _PENDING_WORDS[code]
        waited += 1
        (sleep or _service_sleep)(SERVICE_PENDING_INTERVAL)


def service_state(reader=None, sleep=None):
    """`running`, `stopped`, `pending` or `unknown`: `service_reading`'s
    state without the word."""
    return service_reading(reader, sleep)[0]


# Where a printed hint sends the operator: a section of the user docs.
TROUBLESHOOTING_NOT_READY = "(docs/troubleshooting.md: QuickBooks is not ready)"


def service_refusal(state, word=None):
    """The refusal to connect, or None. `stopped` and a still-`pending`
    service refuse; each text names what to do and says nothing was sent. A
    service that is merely starting is never told to restart the PC."""
    if state == SERVICE_PENDING:
        return ("The Windows service %s is not running (state: %s) even "
                "after waiting %d s, so nothing was sent to QuickBooks. A "
                "service that is %s normally settles within seconds: wait a "
                "minute and run this again. If it stays in this state, look "
                "at it in services.msc and in the Windows event log (System: "
                "Service Control Manager); this tool never starts or stops "
                "a service %s."
                % (QBCF_SERVICE, word or "changing state",
                   int(SERVICE_PENDING_WAIT), word or "changing state",
                   TROUBLESHOOTING_NOT_READY))
    if state != SERVICE_STOPPED:
        return None
    return ("The Windows service %s is not running, so nothing was sent to "
            "QuickBooks. While it is stopped every open fails after minutes "
            "(0x80040408 'Could not start QuickBooks' or 0x8004050e "
            "'Unable to open the company file'), because QuickBooks asks for "
            "an elevation nobody grants in an unattended run. This tool never "
            "starts a service. Start %s as an administrator (services.msc, "
            "Start) or restart the PC, then run this again %s."
            % (QBCF_SERVICE, QBCF_SERVICE, TROUBLESHOOTING_NOT_READY))


def service_unknown_line(state):
    """The one line printed when the state could not be read, or None."""
    if state != SERVICE_UNKNOWN:
        return None
    return ("note: the state of the Windows service %s could not be read "
            "(absent, access denied or not Windows), so it was not checked; "
            "continuing." % QBCF_SERVICE)


def service_cause_line(state, word=None):
    """What to add to a failed open when the service is stopped or still
    pending, or None. Names the state and where the evidence is; it asserts
    nothing else. A pending service (`word` is `service_reading`'s second
    value) is named by that state and is never called stopped: it is on its
    way somewhere, so the line says to wait and look, not to start it."""
    if state == SERVICE_PENDING:
        return ("%s is not running (state: %s) even after waiting %d s. While "
                "it is stopped every unattended open fails (0x80040408 / "
                "0x8004050e); a service that is %s normally settles within "
                "seconds: wait a minute and run this again, and if it stays "
                "in this state look at it in services.msc and in the Windows "
                "event log (System: Service Control Manager) %s."
                % (QBCF_SERVICE, word or "changing state",
                   int(SERVICE_PENDING_WAIT), word or "changing state",
                   TROUBLESHOOTING_NOT_READY))
    if state != SERVICE_STOPPED:
        return None
    return ("%s is stopped. That is the measured cause of every unattended "
            "open failing (0x80040408 / 0x8004050e). Start it as an "
            "administrator (services.msc) or restart the PC, then run this "
            "again %s." % (QBCF_SERVICE, TROUBLESHOOTING_NOT_READY))


def service_preflight(reader=None):
    """(refusal, note): read the state (waiting out a pending one). A refusal
    means stop before the first COM call (exit 4); a note is the one line for
    an unreadable state."""
    state, word = service_reading(reader)
    return service_refusal(state, word), service_unknown_line(state)


# Where an open that fails is diagnosed, in the order to read them. A cause is
# read from these, never guessed.
OPEN_FAILURE_LOGS = (
    "read, in this order: C:\\ProgramData\\Intuit\\QuickBooks\\qbsdklog.txt, "
    "%LOCALAPPDATA%\\Intuit\\QuickBooks\\Log\\<version>\\QBWin.log (<version> is the "
    "folder named after the QuickBooks version in use), and the "
    "Windows event log (System: Service Control Manager)")

# What is printed under `hint:` when the first open fails and a company file
# was NAMED: both tries failed, the path and then `""` (`first_open_paths`).
# Measured: with QuickBooks closed, BeginSession(path) starts it (unattended
# mode); with that file already open, BeginSession(path) fails and
# BeginSession("") opens it. So both failing means no authorization, or a
# QuickBooks that is busy or showing a dialog. BeginSession(path) while a
# DIFFERENT file is open is unmeasured: close that file yourself.
COMPANY_FILE_OPEN_HINT = (
    "a company file was named with --company-file, and both the path and "
    "the file QuickBooks has open were tried. QuickBooks must be closed (it "
    "is then started on that file, which needs the admin's 'allow access "
    "even if QuickBooks is not running' authorization) or have exactly "
    "that file open, and show no dialog. If it has another file open, close "
    "that file in QuickBooks yourself: this tool never switches the open "
    "file. The Windows service QBCFMonitorService must be running. See "
    "docs/troubleshooting.md, QuickBooks cannot open the company file. To "
    "find the cause, "
    + OPEN_FAILURE_LOGS + ".")


def company_file_mismatch_message(source):
    """The refusal for a QuickBooks that has a different file open than the
    one named. Free of both paths: a company file's location is the
    company's, and `source` says which input named the expected one."""
    return ("QuickBooks reports a different company file open than the one "
            "%s names, so nothing was read. Another company's data must "
            "never land in this extract. This tool does not switch the file "
            "QuickBooks has open: close it in QuickBooks, or pass the path "
            "of the file that is open." % source)


def first_open_paths(company_file):
    """The BeginSession arguments a FIRST open tries, in order.

    A named file: the path, then `""`. `""` is the second try and not an
    alternative because of one observation: with QuickBooks closed,
    BeginSession(<path>) launches it unattended and succeeds; while that
    session holds the file, a second RequestProcessor's BeginSession(<same
    path>) fails at once ("Could not start QuickBooks.", HRESULT
    -2147220472) and its BeginSession("") succeeds on the same file. So a
    QuickBooks that already has the named file open -- the interactive case,
    and the state after a crash recovery's reopen -- refuses the path and
    answers `""`. It is the order `extract.SessionHolder.reopen()` already
    uses.

    `""` can open ANY file, so the caller MUST compare what was opened with
    what was named before one request is sent (`company_file_key`); that
    comparison, not the order, is what keeps another company's data out.
    BeginSession(path) while a DIFFERENT file is open stays unmeasured.
    """
    return [company_file, ""] if company_file else [""]


@contextlib.contextmanager
def open_first_session(qbxml, processor=None, company_file=""):
    """`open_session` for a first open: `first_open_paths`, in order.

    Only a failure of the OPEN itself moves to the next path; an exception
    from the body of the `with` is never a reason to open again. The last
    path's error is the one raised.
    """
    paths = first_open_paths(company_file)
    with contextlib.ExitStack() as stack:
        for index, path in enumerate(paths):
            try:
                opened = stack.enter_context(
                    open_session(qbxml, processor, path))
            except QBError:
                if index == len(paths) - 1:
                    raise
                continue
            break
        yield opened


@contextlib.contextmanager
def open_session(qbxml, processor=None, company_file=""):
    """Yield (Session, company file path); always End/Close in finally.

    `company_file` is BeginSession's first argument. "" -- the default, and
    what every first open uses -- means "the company file open in QuickBooks
    right now". A path names the file instead, and that is what makes
    Intuit's unattended mode reachable (ProGuide p.51): with `localQBD`, if
    QuickBooks is NOT running, the SDK launches it in the background on the
    named file -- but only for an application the company's admin authorized
    with "Yes, allow access even if QuickBooks is not running" (p.36); for any
    other application BeginSession returns an error (p.48). Passed by
    `extract.SessionHolder.reopen()` (the path its guard accepted) and by a
    first open that `--company-file` or a root's manifest names
    (`open_first_session`, path first, then `""`).

    `AuthPreferences` is deliberately never touched (p.38): a changed
    preference -- `umpRequired` above all -- makes QuickBooks show its
    authorization dialog again (p.35), and this tool never asks for, grants
    or changes an authorization. It only USES the one the admin gave.
    """
    if processor is None:
        processor = _create_processor()
    connected = False
    ticket = None
    try:
        name, refusal = app_name()
        if refusal:
            # main() refuses this before connecting; this is the backstop.
            raise QBError(refusal)
        _com(processor.OpenConnection2, "", name, LOCAL_QBD)
        connected = True
        ticket = _com(processor.BeginSession, str(company_file or ""),
                      FILE_OPEN_DO_NOT_CARE)
        company_file = _com(processor.GetCurrentCompanyFileName, ticket)
        yield Session(processor, ticket, qbxml), company_file
    finally:
        if ticket is not None:
            with contextlib.suppress(Exception):
                processor.EndSession(ticket)
        if connected:
            with contextlib.suppress(Exception):
                processor.CloseConnection()
