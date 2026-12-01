"""Tests for spike.py and the shared qbxml.py layer.
Run from the repository root: py -3.12 -m unittest tests.test_spike

Stdlib unittest, fake response XML and a fake request processor: no
QuickBooks, no pywin32.
"""

import _io
import builtins
import contextlib
import io
import json
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

try:
    import _winapi
except ImportError:     # not Windows
    _winapi = None

from tests import SRC_DIR  # noqa: E402  (puts src/ and tools/ on sys.path)
from ledgerferry import qbxml  # noqa: E402
from ledgerferry import spike  # noqa: E402

# The suite never reads the real Windows service manager. A main() that was
# not handed a `service` seam would read QBCFMonitorService on whatever
# machine runs the tests -- and a stopped service makes main() refuse (exit 4),
# which would fail every test that runs it. So the default reader is replaced
# for the whole suite (test_extract imports this module) with one that answers
# RUNNING; a test that needs another answer injects `service=` or patches this
# name for its own block.
qbxml.query_service_state = lambda name=qbxml.QBCF_SERVICE: 4
# The wait for a PENDING service is never slept for real either: the sleep is
# replaced for the whole suite by a recorder, so a test asserts how long the
# code WOULD have waited (`SERVICE_SLEPT`, cleared by the test that reads it).
SERVICE_SLEPT = []
qbxml._service_sleep = SERVICE_SLEPT.append


class ServiceSeq:
    """A fake service reader (the `service` seam): answers `states` in order,
    then `then`, and counts how often it was asked. A state is a Windows
    state number (4 running, 1 stopped) or an exception to raise."""

    def __init__(self, *states, then=4):
        self.states = list(states)
        self.then = then
        self.calls = 0

    def __call__(self):
        index, self.calls = self.calls, self.calls + 1
        value = self.states[index] if index < len(self.states) else self.then
        if isinstance(value, BaseException):
            raise value
        return value


SENTINEL_NAME = "SENTINEL_NAME_123"
SENTINEL_ID = "SENTINEL_ID_789"
SENTINEL_ADDR = "SENTINEL_ADDR_456"
SENTINEL_FILE = "SENTINEL_FILE_901.pdf"


# --- no real company-file name on disk -------------------------------------
#
# QuickBooks' Windows service QBCFMonitorService watches the filesystem and
# reacts to EVERY new `*.QBW`, the suite's temp ones included: it writes
# `<name>.QBW.ND`, `.DSN` and a `.SearchIndex` folder next to it (hundreds of
# log lines in seconds) and can crash under that load (System event 7034),
# after which every QuickBooks open on the machine fails until an
# administrator starts it. So no test may create a file whose name
# has `.qbw` in it. A fixture that must exist on disk uses `COMPANY_FILE`
# (the production code never looks at the extension). Two layers, both for
# the whole suite (test_extract imports this module):
#   1. The guard hooks, in this process, every route Python has to create a
#      file or directory, and fails the test that did it BEFORE the file
#      exists, naming it: `open`/`io.open`/`_io.open`/`io.FileIO`, `os.open`,
#      `os.mkdir` (so `os.makedirs`, `tempfile.mkdtemp`), `os.rename`/
#      `replace`/`link`/`symlink` (so `shutil.move` on one volume),
#      `_winapi.CopyFile2` (what `shutil.copy2`, `copytree` and a cross-volume
#      `move` call on Windows 3.12 before any `open`), thereby also
#      `Path.write_*`/`touch`, `shutil.copyfile`, `tempfile.NamedTemporaryFile`;
#      and a `subprocess` command line that NAMES a `.qbw` path.
#   2. What no hook can see -- a child process that builds the name itself,
#      `ctypes`/`_winapi.CreateFile`, a route added by a later Python -- is
#      caught by the backstop: `TolerantTemporaryDirectory` scans its tree for
#      a `.qbw` name before it removes it and fails the test that owned the
#      directory. A `.qbw` created outside a temp directory is not seen.

COMPANY_FILE = "sample.company"
OTHER_COMPANY_FILE = "other-company.company"
_WRITE_FLAGS = (os.O_CREAT | os.O_WRONLY | os.O_RDWR | os.O_APPEND
                | os.O_TRUNC)


def real_company_file_name(path):
    """True when `path` (str, bytes, PathLike) names a file with `.qbw` in
    its last component, any case: `sample.QBW`, `sample.QBW.ND`, `Co.qbw`."""
    try:
        return ".qbw" in os.path.basename(os.fsdecode(path)).lower()
    except (TypeError, ValueError):
        return False


def refuse_real_company_file(path):
    if real_company_file_name(path):
        raise AssertionError(
            "a test wrote a real company-file name on disk (%s): "
            "QBCFMonitorService reacts to every new .QBW; use "
            "test_spike.COMPANY_FILE" % os.path.basename(os.fsdecode(path)))


def _guard_open(real_open):
    def guarded(file, mode="r", *args, **kwargs):
        if any(letter in str(mode) for letter in "wax+"):
            refuse_real_company_file(file)
        return real_open(file, mode, *args, **kwargs)
    guarded.__wrapped__ = real_open
    return guarded


def _guard_os_open(real):
    def guarded(path, flags, *args, **kwargs):
        if flags & _WRITE_FLAGS:
            refuse_real_company_file(path)
        return real(path, flags, *args, **kwargs)
    guarded.__wrapped__ = real
    return guarded


def _guard_target(real, position):
    """For `os.rename`, `replace`, `link`, `symlink`: the target is created."""
    def guarded(*args, **kwargs):
        refuse_real_company_file(args[position] if len(args) > position
                                 else kwargs.get("dst"))
        return real(*args, **kwargs)
    guarded.__wrapped__ = real
    return guarded


def _guard_first(real):
    """For `os.mkdir`: the path (argument 0) is created."""
    def guarded(path, *args, **kwargs):
        refuse_real_company_file(path)
        return real(path, *args, **kwargs)
    guarded.__wrapped__ = real
    return guarded


def _guard_file_io(real):
    """`io.FileIO(name, mode)`: a subclass, because the C type is created
    in one place and the name is looked up at call time."""
    class GuardedFileIO(real):
        def __init__(self, file, mode="r", *args, **kwargs):
            if not isinstance(file, int) and any(
                    letter in str(mode) for letter in "wax+"):
                refuse_real_company_file(file)
            super().__init__(file, mode, *args, **kwargs)
    GuardedFileIO.__wrapped__ = real
    return GuardedFileIO


def _guard_popen(real):
    """A child process whose command line names a `.qbw` path."""
    class GuardedPopen(real):
        def __init__(self, args, *more, **kwargs):
            parts = [args] if isinstance(args, (str, bytes, os.PathLike)) \
                else list(args)
            for part in parts:
                try:
                    text = os.fsdecode(part)
                except (TypeError, ValueError):
                    continue
                if ".qbw" in text.lower():
                    raise AssertionError(
                        "a test started a child process whose command line "
                        "names a company-file path: the child may "
                        "create it; use test_spike.COMPANY_FILE")
            super().__init__(args, *more, **kwargs)
    GuardedPopen.__wrapped__ = real
    return GuardedPopen


def install_company_file_guard():
    if getattr(builtins.open, "__wrapped__", None) is not None:
        return          # already installed (test_extract imports us)
    builtins.open = io.open = _io.open = _guard_open(builtins.open)
    io.FileIO = _io.FileIO = _guard_file_io(_io.FileIO)
    os.open = _guard_os_open(os.open)
    os.mkdir = _guard_first(os.mkdir)
    for name in ("rename", "replace", "link", "symlink"):
        setattr(os, name, _guard_target(getattr(os, name), 1))
    if _winapi is not None and hasattr(_winapi, "CopyFile2"):
        _winapi.CopyFile2 = _guard_target(_winapi.CopyFile2, 1)
    subprocess.Popen = _guard_popen(subprocess.Popen)


def company_file_names_under(directory, walk=os.walk):
    """Every name under `directory` (files and directories) with `.qbw` in
    it. The backstop's scan; `walk` is the test seam."""
    found = []
    for _top, dirs, names in walk(directory):
        found += [name for name in list(dirs) + list(names)
                  if real_company_file_name(name)]
    return found


install_company_file_guard()


class TolerantTemporaryDirectory(tempfile.TemporaryDirectory):
    """A `TemporaryDirectory` whose cleanup never raises.

    `ignore_cleanup_errors=True` is not enough: Python 3.12's `onexc` handler
    calls `_resetperms` (a `chmod`) on a file it could not delete, and that
    `chmod` is outside the handler's own `ignore_errors` test, so a file that
    QuickBooks' DB manager (QBDBMgrN.exe) has just created and holds open
    still raises `PermissionError` (WinError 32 or 5) out of `cleanup()`.
    The race is rare (a few raises in 1,200 create-and-clean cycles of a dummy
    `.QBW` with the real QuickBooks services running). The holder is not ours,
    so the cleanup tries once more with the stdlib's own `ignore_errors` and
    leaves whatever QuickBooks still holds for the OS temp cleaner.
    """

    def cleanup(self):
        # The backstop of the no-`.qbw` rule: whatever route made one (a
        # child process, ctypes), the test that owned this directory fails.
        found = (company_file_names_under(self.name)
                 if os.path.isdir(self.name) else [])
        try:
            super().cleanup()
        except OSError:
            shutil.rmtree(self.name, ignore_errors=True)
        if found:
            raise AssertionError(
                "a test left a real company-file name on disk (%s): "
                "QBCFMonitorService reacts to every new .QBW; use "
                "test_spike.COMPANY_FILE" % ", ".join(sorted(set(found))))


def temp_dir():
    """A temporary directory that is cleaned up tolerantly.

    QuickBooks' own services (QBCFMonitorService, QBDBMgrN.exe), when they
    run on the test machine, open every new `.QBW` -- the suite's dummy files
    included -- write `<name>.QBW.ND` / `.DSN` next to it and hold them open
    for a while, so removing the directory can fail with WinError 32. That is
    QuickBooks' file, not one of ours, so it never fails a test.
    """
    return TolerantTemporaryDirectory(ignore_cleanup_errors=True)


def ours(directory):
    """`sorted(os.listdir(directory))` without QuickBooks' own sidecars.

    Only the files QuickBooks' services write next to a `.QBW` that IS in
    the directory are left out (`<name>.QBW.ND`, `<name>.QBW.DSN`,
    `<name>.TLG`), so an assertion about what the tool wrote still sees
    every file of ours -- and any other file a test did not expect.
    """
    names = os.listdir(directory)
    sidecars = set()
    for name in names:
        if name.lower().endswith(".qbw"):
            sidecars.update({(name + ".ND").lower(), (name + ".DSN").lower(),
                             (name[:-4] + ".TLG").lower()})
    return sorted(name for name in names if name.lower() not in sidecars)


# --- fake QuickBooks --------------------------------------------------------

def rs_xml(tag, status=0, severity="Info", message="Status OK", attrs="", inner=""):
    # The message is XML-escaped, which QuickBooks' own responses do and this
    # helper did not: a 3151/3152 message QUOTES the offending element name
    # (`Cannot use the element "X" in this request.`), and an unescaped `"`
    # inside an attribute makes the whole response unparseable -- which the
    # tool would record as "response is not well-formed XML", i.e. as its own
    # bug rather than as QuickBooks' answer.
    return ('<%s statusCode="%s" statusSeverity="%s" statusMessage="%s"%s>%s</%s>'
            % (tag, status, severity, xml_escape(message, {'"': "&quot;"}),
               attrs, inner, tag))


def wrap(*parts):
    return ('<?xml version="1.0" ?><?qbxml version="13.0"?><QBXML>'
            '<QBXMLMsgsRs>%s</QBXMLMsgsRs></QBXML>' % "".join(parts))


def request_of(xml):
    """(tag, element) of the single request in an outgoing envelope -- a
    QBXMLMsgsRq one, or the QBXMLSubscriptionMsgsRq the three subscription
    queries are members of."""
    root = ET.fromstring(xml)
    msgs = root.find("QBXMLMsgsRq")
    if msgs is None:
        msgs = root.find("QBXMLSubscriptionMsgsRq")
    child = list(msgs)[0]
    return child.tag, child


class com_error(Exception):  # same name as pywintypes.com_error
    pass


def method_error(scode, description):
    """The real shape of a failed COM method call in pywin32:
    (DISP_E_EXCEPTION, 'Exception occurred.', (wcode, source, description,
    helpfile, helpcontext, scode), None)."""
    return com_error(-2147352567, "Exception occurred.",
                     (0, "QBXMLRP2.RequestProcessor", description, None, 0, scode), None)


class FakeProcessor:
    def __init__(self, responder):
        self.responder = responder
        self.requests = []
        self.subscription_requests = []
        self.calls = []
        self.fail = {}  # method name -> exception to raise

    def _call(self, name, *args):
        self.calls.append((name,) + args)
        if name in self.fail:
            raise self.fail[name]

    def OpenConnection2(self, *args):
        self._call("OpenConnection2", *args)

    def BeginSession(self, *args):
        self._call("BeginSession", *args)
        return "TICKET-1"

    def GetCurrentCompanyFileName(self, *args):
        self._call("GetCurrentCompanyFileName", *args)
        return getattr(self, "company_file", r"C:\fake\company.qbw")

    def ProcessRequest(self, ticket, xml):
        self._call("ProcessRequest", ticket)
        self.requests.append(xml)
        return self.responder(xml)

    def ProcessSubscription(self, xml):
        """RequestProcessor.ProcessSubscription: no ticket, and the answer
        comes back in QBXMLSubscriptionMsgsRs. Kept apart from `requests`,
        whose every entry is a QBXMLMsgsRq message."""
        self._call("ProcessSubscription")
        self.subscription_requests.append(xml)
        return self.responder(xml).replace(
            "QBXMLMsgsRs>", "QBXMLSubscriptionMsgsRs>")

    def EndSession(self, *args):
        self._call("EndSession", *args)

    def CloseConnection(self, *args):
        self._call("CloseConnection", *args)


def session_for(responder):
    proc = FakeProcessor(responder)
    return qbxml.Session(proc, "TICKET-1"), proc


def customer_target():
    return next(t for t in spike.COUNT_TARGETS if t.name == "Customer")


def invoice_target():
    return next(t for t in spike.COUNT_TARGETS if t.name == "Invoice")


def ret(tag, **fields):
    inner = "".join("<%s>%s</%s>" % (k, v, k) for k, v in fields.items())
    return "<%s>%s</%s>" % (tag, inner, tag)


def txn_ret(txn_type, date):
    return ret("TransactionRet", TxnType=txn_type, TxnID=SENTINEL_ID, TxnDate=date)


# --- the script runs the way the runbook starts it --------------------------

class IsolatedModeTests(unittest.TestCase):
    def test_the_script_imports_its_siblings_under_py_isolated(self):
        """`py -3.12 -I spike.py` would fail with "No module named 'qbxml'"
        -- `-I` implies `-P`, so the script's own directory is not on
        sys.path. The module therefore runs as `python -m ledgerferry.spike`;
        started under `-I` from another directory with only the package's
        parent on sys.path and `--help` (argparse exits 0 before anything
        connects), its package imports are the only thing that can fail."""
        code = ("import runpy, sys; sys.path.insert(0, %r); "
                "sys.argv = ['spike', '--help']; "
                "runpy.run_module('ledgerferry.spike', run_name='__main__', "
                "alter_sys=True)" % SRC_DIR)
        with tempfile.TemporaryDirectory() as elsewhere:
            done = subprocess.run([sys.executable, "-I", "-c", code],
                                  cwd=elsewhere, capture_output=True,
                                  text=True, timeout=120)
        self.assertEqual(done.returncode, 0, done.stderr[-2000:])
        self.assertNotIn("ModuleNotFoundError", done.stderr)


# --- the payroll transactions are counted the way they are extracted -------

class PayrollCountShapeTests(unittest.TestCase):
    """On the Rock Castle sample, `PaycheckQueryRq` with `IncludeRetElement
    TxnID` answers status 0 with NO Ret (count 0), while the extractor's
    request without it gets 79 Rets and the spike's own TransactionQuery
    tally says 79."""

    def responder(self, paychecks, tallied):
        def answer(xml):
            tag, element = request_of(xml)
            rs_tag = tag[:-2] + "Rs"
            if tag == "PaycheckQueryRq":
                # QuickBooks' answer: nothing with IncludeRetElement.
                count = (0 if element.find("IncludeRetElement") is not None
                         else paychecks)
                return wrap(rs_xml(rs_tag, inner="<PaycheckRet />" * count))
            if tag == "TransactionQueryRq":
                return wrap(rs_xml(rs_tag, attrs=' iteratorID="{X}" '
                                   'iteratorRemainingCount="0"',
                                   inner="".join(
                                       txn_ret("Paycheck", "2026-11-%02d"
                                               % (i + 1))
                                       for i in range(tallied))))
            return full_responder(xml) if tag in (
                "HostQueryRq", "CompanyQueryRq") else wrap(
                    rs_xml(rs_tag, status=1, message="none"))
        return answer

    def run_spike(self, paychecks, tallied):
        session, proc = session_for(self.responder(paychecks, tallied))
        result = spike.run(session, None, qbxml="13.0", last_year=2026,
                           say=lambda *_args: None)
        return result, proc

    def test_the_payroll_family_is_counted_without_include_ret_element(self):
        """The break: put `IncludeRetElement` back and Paycheck counts 0."""
        paycheck = next(t for t in spike.COUNT_TARGETS
                        if t.name == "Paycheck")
        for iterator in (True, False):
            self.assertNotIn("IncludeRetElement",
                             spike.count_body(paycheck, iterator))
        # The other families keep their ID-only request.
        self.assertIn("<IncludeRetElement>ListID</IncludeRetElement>",
                      spike.count_body(customer_target(), False))
        result, _proc = self.run_spike(paychecks=3, tallied=3)
        self.assertEqual(result["counts"]["Paycheck"]["count"], 3)
        self.assertFalse([e for e in result["errors"]
                          if e["step"] == "count:Paycheck"])

    def test_the_tally_is_read_under_each_querys_own_txn_type(self):
        """qbxml180.xsd's TxnType spells two payroll
        queries differently (LiabilityAdjustment, YTDAdjustment) and has
        none for PayrollPriorPayment -- which is named as not comparable,
        never compared with a zero."""
        self.assertEqual(spike.tally_txn_type("PayrollLiabilityAdjustment"),
                         "LiabilityAdjustment")
        self.assertEqual(spike.tally_txn_type("PayrollYearToDateAdjustment"),
                         "YTDAdjustment")
        self.assertIsNone(spike.tally_txn_type("PayrollPriorPayment"))
        self.assertEqual(spike.tally_txn_type("Invoice"), "Invoice")
        family = {t.name for t in spike.COUNT_TARGETS
                  if t.family in spike.COUNT_WITHOUT_INCLUDE_FAMILIES}
        self.assertEqual(family, set(spike.TALLY_TXN_TYPE))
        counts = {"PayrollLiabilityAdjustment": {"method": "ids", "count": 3},
                  "PayrollPriorPayment": {"method": "ids", "count": 2},
                  "Paycheck": {"method": "ids", "count": 0}}
        errors = spike.payroll_count_errors(
            counts, {"LiabilityAdjustment": {"count": 3}})
        self.assertEqual([e["step"] for e in errors],
                         ["count:PayrollPriorPayment"])
        self.assertIn("no TxnType", errors[0]["message"])

    def test_a_count_that_disagrees_with_the_tally_is_an_error(self):
        """Two counts of the same transactions that disagree are recorded,
        never silently resolved."""
        result, _proc = self.run_spike(paychecks=2, tallied=5)
        self.assertEqual(result["counts"]["Paycheck"]["count"], 2)
        self.assertEqual(result["transactions"]["Paycheck"]["count"], 5)
        errors = [e for e in result["errors"] if e["step"] == "count:Paycheck"]
        self.assertEqual(len(errors), 1)
        self.assertIn("(2) disagrees with TransactionQuery's tally (5)",
                      errors[0]["message"])
        spike.validate_result(result)


# --- read-only guarantee ----------------------------------------------------

class AllowListTests(unittest.TestCase):
    def test_every_name_ends_with_queryrq(self):
        self.assertTrue(qbxml.ALLOWED_REQUESTS)
        for name in qbxml.ALLOWED_REQUESTS:
            self.assertTrue(name.endswith("QueryRq"), name)

    def test_no_write_request_names_in_module_source(self):
        for module in (spike, qbxml):
            with self.subTest(module.__name__):
                with open(module.__file__, encoding="utf-8") as handle:
                    source = handle.read()
                # Only the guard regex may mention these; no request/element
                # name may.
                self.assertEqual(re.findall(r"\w(?:Add|Mod|Del|Void)R[qs]\b", source), [])

    def test_every_registry_entry_is_allowed_as_a_query(self):
        # The names the extractor needs on top of what the spike counts.
        extra = ("DataExtDef", "Preferences", "Template", "TxnDeleted",
                 "ListDeleted", "GeneralSummaryReport", "GeneralDetailReport",
                 "CustomDetailReport")
        for name in extra:
            with self.subTest(name):
                self.assertIn(name + "QueryRq", qbxml.ALLOWED_REQUESTS)
        for family, entries in qbxml.QUERY_REGISTRY.items():
            for entry in entries:
                with self.subTest("%s/%s" % (family, entry)):
                    tag = entry + "QueryRq"
                    self.assertTrue(tag.endswith("QueryRq"), tag)
                    self.assertIn(tag, qbxml.ALLOWED_REQUESTS)

    def test_registry_entry_that_is_not_a_query_is_refused_at_import(self):
        # build_allow_list runs at import time; this is that assertion.
        for label, entry in {
            "a write request": "InvoiceAddRq",
            "a response tag": "CustomerQueryRs",
            "not a plain type name": "Customer QueryRq",
            "markup": "<Customer>",
            "empty": "",
            "not a string": 7,
            # "$" would also match just before a trailing newline, and
            # "Customer\n" would derive "Customer\nQueryRq".
            "trailing newline": "Customer\n",
        }.items():
            with self.subTest(label), self.assertRaises(AssertionError):
                qbxml.build_allow_list({"bad": (entry,)})

    def test_registry_entry_becomes_exactly_one_query_tag(self):
        self.assertEqual(qbxml.build_allow_list({"x": ("Customer", "Invoice")}),
                         frozenset({"CustomerQueryRq", "InvoiceQueryRq"}))

    def test_all_count_targets_are_allowed(self):
        for target in spike.COUNT_TARGETS:
            self.assertIn(target.name + "QueryRq", qbxml.ALLOWED_REQUESTS)
        self.assertEqual(len({t.name for t in spike.COUNT_TARGETS}), len(spike.COUNT_TARGETS))


class SendGuardTests(unittest.TestCase):
    def envelope_with(self, inner):
        return qbxml.envelope("13.0", inner)

    def test_rejects_write_and_unknown_requests(self):
        bad = {
            "InvoiceAdd": "<InvoiceAddRq><InvoiceAdd/></InvoiceAddRq>",
            "CustomerMod": "<CustomerModRq><CustomerMod/></CustomerModRq>",
            "TxnDel": "<TxnDelRq><TxnDelType>Invoice</TxnDelType></TxnDelRq>",
            "TxnVoid": "<TxnVoidRq/>",
            "unknown query": "<FooQueryRq/>",
            "write mixed with a query": "<CustomerQueryRq/><InvoiceAddRq/>",
            "write nested in a query": "<CustomerQueryRq><TxnVoidRq/></CustomerQueryRq>",
            "response-type write element": "<CustomerQueryRq><CustomerModRs/></CustomerQueryRq>",
        }
        for label, inner in bad.items():
            with self.subTest(label):
                session, proc = session_for(lambda xml: wrap())
                with self.assertRaises(qbxml.ReadOnlyViolation):
                    session.send(self.envelope_with(inner))
                self.assertEqual(proc.requests, [], "ProcessRequest must not be reached")

    def test_rejects_malformed_or_wrong_envelope(self):
        session, proc = session_for(lambda xml: wrap())
        good = self.envelope_with("<CustomerQueryRq/>")
        for label, xml in {
            "malformed": "<QBXML><QBXMLMsgsRq>",
            "doctype": '<!DOCTYPE x [<!ENTITY a "b">]>' + good,
            "stop on error": good.replace("continueOnError", "stopOnError"),
            "empty": self.envelope_with(""),
            "wrong root": "<Other><QBXMLMsgsRq onError=\"continueOnError\"><CustomerQueryRq/></QBXMLMsgsRq></Other>",
        }.items():
            with self.subTest(label):
                with self.assertRaises(qbxml.ReadOnlyViolation):
                    session.send(xml)
        self.assertEqual(proc.requests, [])

    def test_accepts_every_query_we_build(self):
        session, proc = session_for(lambda xml: wrap())
        for label, xml in spike.dry_run_requests("13.0"):
            with self.subTest(label):
                session.send(xml)
        self.assertEqual(len(proc.requests), len(spike.dry_run_requests("13.0")))


# --- the request builder ----------------------------------------------------

class QueryBodyTests(unittest.TestCase):
    """Child order is a contract: qbXML validates a schema sequence, so a
    wrong order makes QuickBooks reject the whole request. The expected
    strings below are written out by hand from the schema sequence."""

    def test_list_query_child_order(self):
        body = qbxml.query_body(
            "Customer", iterator="Start", iterator_id="{IT}", max_returned=100,
            active_all=True,
            filters="<FromModifiedDate>2026-01-01</FromModifiedDate>",
            include=("ListID", "Name"), owner_id="0")
        self.assertEqual(body, (
            '<CustomerQueryRq iterator="Start" iteratorID="{IT}">'
            "<MaxReturned>100</MaxReturned>"
            "<ActiveStatus>All</ActiveStatus>"
            "<FromModifiedDate>2026-01-01</FromModifiedDate>"
            "<IncludeRetElement>ListID</IncludeRetElement>"
            "<IncludeRetElement>Name</IncludeRetElement>"
            "<OwnerID>0</OwnerID>"
            "</CustomerQueryRq>"))

    def test_transaction_query_child_order(self):
        body = qbxml.query_body(
            "Invoice", max_returned=500,
            filters=("<TxnDateRangeFilter><FromTxnDate>2026-01-01</FromTxnDate>"
                     "</TxnDateRangeFilter>"),
            paid_status="NotPaidOnly", include_line_items=True,
            include_linked_txns=True, include=("TxnID",), owner_id="0")
        self.assertEqual(body, (
            "<InvoiceQueryRq>"
            "<MaxReturned>500</MaxReturned>"
            "<TxnDateRangeFilter><FromTxnDate>2026-01-01</FromTxnDate>"
            "</TxnDateRangeFilter>"
            "<PaidStatus>NotPaidOnly</PaidStatus>"
            "<IncludeLineItems>1</IncludeLineItems>"
            "<IncludeLinkedTxns>1</IncludeLinkedTxns>"
            "<IncludeRetElement>TxnID</IncludeRetElement>"
            "<OwnerID>0</OwnerID>"
            "</InvoiceQueryRq>"))

    def test_both_families_pass_the_read_only_guard(self):
        bodies = [
            qbxml.query_body("Customer", max_returned=1, active_all=True,
                             include=("ListID",), owner_id="0"),
            qbxml.query_body("Invoice", paid_status="All", include_line_items=True,
                             include_linked_txns=True, owner_id="0"),
        ]
        session, proc = session_for(lambda xml: wrap())
        for body in bodies:
            with self.subTest(body[:20]):
                session.send(qbxml.envelope("13.0", body))
        self.assertEqual(len(proc.requests), 2)

    def test_line_item_and_linked_txn_flags_are_absent_unless_asked_for(self):
        body = qbxml.query_body("Invoice", include=("TxnID",))
        self.assertEqual(body, "<InvoiceQueryRq>"
                               "<IncludeRetElement>TxnID</IncludeRetElement>"
                               "</InvoiceQueryRq>")
        for label, kwargs in {
            "both false": {"include_line_items": False, "include_linked_txns": False},
            "line items only": {"include_line_items": True},
            "linked txns only": {"include_linked_txns": True},
        }.items():
            with self.subTest(label):
                out = qbxml.query_body("Invoice", **kwargs)
                self.assertEqual("<IncludeLineItems>1</IncludeLineItems>" in out,
                                 bool(kwargs.get("include_line_items")))
                self.assertEqual("<IncludeLinkedTxns>1</IncludeLinkedTxns>" in out,
                                 bool(kwargs.get("include_linked_txns")))

    def test_bad_owner_id_is_refused(self):
        for bad in ("a", "0; drop", "", "0 ", "1.0", "-1", "٣", "<OwnerID>", "0\n"):
            with self.subTest(bad), self.assertRaises(ValueError):
                qbxml.query_body("Customer", owner_id=bad)
        self.assertIn("<OwnerID>0</OwnerID>", qbxml.query_body("Customer", owner_id="0"))

    def test_bad_paid_status_is_refused(self):
        for bad in ("Paid", "paidonly", "", "All ", "All</PaidStatus><x>"):
            with self.subTest(bad), self.assertRaises(ValueError):
                qbxml.query_body("Invoice", paid_status=bad)
        for good in sorted(qbxml.PAID_STATUSES):
            with self.subTest(good):
                self.assertIn("<PaidStatus>%s</PaidStatus>" % good,
                              qbxml.query_body("Invoice", paid_status=good))

    def test_an_argument_the_family_cannot_carry_is_refused(self):
        # Per the qbXML schema: ActiveStatus is in ListFilter only;
        # PaidStatus / IncludeLineItems / IncludeLinkedTxns are in the
        # per-type transaction queries only (not in TransactionQuery, and
        # IncludeLineItems also in PayrollTxnQuery); OwnerID is in the list
        # and transaction queries plus exactly three named types --
        # DataExtDefQuery, AlertQuery and CompanyQuery.
        for label, (name, kwargs) in {
            "ActiveStatus on a transaction query": ("Invoice", {"active_all": True}),
            "ActiveStatus on TransactionQuery": ("Transaction", {"active_all": True}),
            "ActiveStatus on a list that has none": ("Template", {"active_all": True}),
            "ActiveStatus on a meta query": ("Host", {"active_all": True}),
            "PaidStatus on a list query": ("Customer", {"paid_status": "All"}),
            "PaidStatus on TransactionQuery": ("Transaction", {"paid_status": "All"}),
            "PaidStatus on a meta query": ("Preferences", {"paid_status": "All"}),
            "IncludeLineItems on a list query": ("Customer", {"include_line_items": True}),
            "IncludeLineItems on TransactionQuery": ("Transaction", {"include_line_items": True}),
            "IncludeLinkedTxns on a list query": ("Customer", {"include_linked_txns": True}),
            "IncludeLinkedTxns on TransactionQuery": ("Transaction", {"include_linked_txns": True}),
            # qbxml130.xsd: group TemplateQuery is IncludeRetElement* only and
            # group BillingRateQuery is choice(ListID*|FullName*|
            # BillingRateFilter) -> IncludeRetElement*. Task 2 sends OwnerID 0
            # on every list query to pull custom fields; without this gate it
            # would send it to TemplateQueryRq too, QuickBooks would reject the
            # request and the Template records would vanish from the export.
            "OwnerID on Template": ("Template", {"owner_id": "0"}),
            "OwnerID on BillingRate": ("BillingRate", {"owner_id": "0"}),
            "OwnerID on TransactionQuery": ("Transaction", {"owner_id": "0"}),
            "OwnerID on Host": ("Host", {"owner_id": "0"}),
            # "OwnerID on Company" is deliberately absent: group CompanyQuery
            # is IncludeRetElement* then OwnerID* in qbxml130.xsd and
            # qbxml180.xsd alike, so a refusal there would not match the
            # schema. The positive assertion is in
            # test_each_family_still_builds_what_it_can_carry.
            "OwnerID on Preferences": ("Preferences", {"owner_id": "0"}),
            "OwnerID on TxnDeleted": ("TxnDeleted", {"owner_id": "0"}),
            "OwnerID on ListDeleted": ("ListDeleted", {"owner_id": "0"}),
            "OwnerID on a summary report": ("GeneralSummaryReport", {"owner_id": "0"}),
            "OwnerID on a detail report": ("GeneralDetailReport", {"owner_id": "0"}),
            "OwnerID on a custom detail report": ("CustomDetailReport", {"owner_id": "0"}),
        }.items():
            with self.subTest(label), self.assertRaises(ValueError):
                qbxml.query_body(name, **kwargs)

    def test_the_refusal_names_the_argument_and_the_family_but_no_value(self):
        with self.assertRaises(ValueError) as ctx:
            qbxml.query_body("Transaction", paid_status="NotPaidOnly")
        message = str(ctx.exception)
        self.assertIn("paid_status", message)
        self.assertIn("meta", message)
        self.assertNotIn("NotPaidOnly", message)

    def test_each_family_still_builds_what_it_can_carry(self):
        self.assertEqual(
            qbxml.query_body("Customer", active_all=True, owner_id="0"),
            "<CustomerQueryRq><ActiveStatus>All</ActiveStatus>"
            "<OwnerID>0</OwnerID></CustomerQueryRq>")
        self.assertEqual(
            qbxml.query_body("Invoice", paid_status="All", include_line_items=True,
                             include_linked_txns=True, owner_id="0"),
            "<InvoiceQueryRq><PaidStatus>All</PaidStatus>"
            "<IncludeLineItems>1</IncludeLineItems>"
            "<IncludeLinkedTxns>1</IncludeLinkedTxns>"
            "<OwnerID>0</OwnerID></InvoiceQueryRq>")
        # The three types outside the list/transaction families whose group
        # declares OwnerID. All three are read from qbxml180.xsd:
        #   DataExtDefQuery  choice(OwnerID* | AssignToObject*)
        #   AlertQuery       OwnerID, REQUIRED and the only child
        #   CompanyQuery     IncludeRetElement* then OwnerID*
        # Company is asserted here because its absence was the defect: the
        # company record's own custom fields were never requested, and a test
        # asserting the opposite refusal is what held it in place.
        for name in ("DataExtDef", "Alert", "Company"):
            with self.subTest(name):
                self.assertEqual(
                    qbxml.query_body(name, owner_id="0"),
                    "<%sQueryRq><OwnerID>0</OwnerID></%sQueryRq>"
                    % (name, name))

    def test_an_argument_left_at_its_default_is_never_refused(self):
        # count_body passes active_all=False for every transaction target and
        # for Template/BillingRate, and MaxReturned is deliberately not
        # restricted: the Template iterator probe must still be buildable.
        self.assertEqual(qbxml.query_body("Invoice", active_all=False), "<InvoiceQueryRq/>")
        self.assertEqual(
            qbxml.query_body("Template", active_all=False, max_returned=1,
                             include=("ListID",)),
            "<TemplateQueryRq><MaxReturned>1</MaxReturned>"
            "<IncludeRetElement>ListID</IncludeRetElement></TemplateQueryRq>")
        self.assertEqual(
            qbxml.query_body("Transaction", paid_status=None, include_line_items=False,
                             include_linked_txns=False, owner_id=None),
            "<TransactionQueryRq/>")

    def test_a_request_outside_the_allow_list_cannot_be_built(self):
        for bad in ("InvoiceAdd", "Foo", "Customer "):
            with self.subTest(bad), self.assertRaises(ValueError):
                qbxml.query_body(bad)

    def test_bad_include_element_is_refused(self):
        for bad in ("List ID", "ListID>", "", "ListID<x", "ListID\n"):
            with self.subTest(bad), self.assertRaises(ValueError):
                qbxml.query_body("Customer", include=(bad,))

    def test_bad_qbxml_version_is_refused_by_the_envelope(self):
        for bad in ("13", "abc", "13.00", "1.0.0", "13.0\n", " 13.0"):
            with self.subTest(bad), self.assertRaises(ValueError):
                qbxml.envelope(bad, "<HostQueryRq/>")


# --- counting ---------------------------------------------------------------

class CountTests(unittest.TestCase):
    def test_iterator_count_is_rets_plus_remaining(self):
        def responder(xml):
            return wrap(rs_xml(
                "CustomerQueryRs", attrs=' iteratorID="{X}" iteratorRemainingCount="41"',
                inner=ret("CustomerRet", ListID=SENTINEL_ID, Name=SENTINEL_NAME)))
        session, proc = session_for(responder)
        entry = spike.count_target(session, customer_target())
        self.assertEqual(entry["method"], "iterator")
        self.assertEqual(entry["count"], 42)  # 1 returned + 41 remaining
        self.assertEqual(entry["statusCode"], 0)
        self.assertEqual(len(proc.requests), 2)  # probe + Stop
        tag, element = request_of(proc.requests[0])
        self.assertEqual(element.get("iterator"), "Start")
        self.assertEqual(element.findtext("MaxReturned"), "1")
        self.assertEqual(element.findtext("ActiveStatus"), "All")
        self.assertEqual([e.text for e in element.findall("IncludeRetElement")], ["ListID"])

    def test_iterator_is_stopped_after_counting_and_stop_failure_is_ignored(self):
        def responder(xml):
            _tag, element = request_of(xml)
            if element.get("iterator") == "Stop":
                raise method_error(-2147220480, "iterator gone")
            return wrap(rs_xml("CustomerQueryRs", attrs=' iteratorID="{X}" iteratorRemainingCount="41"',
                               inner=ret("CustomerRet", ListID="L1")))
        session, proc = session_for(responder)
        entry = spike.count_target(session, customer_target())
        self.assertEqual((entry["method"], entry["count"]), ("iterator", 42))
        tag, stop = request_of(proc.requests[1])
        self.assertEqual(tag, "CustomerQueryRq")
        self.assertEqual((stop.get("iterator"), stop.get("iteratorID")), ("Stop", "{X}"))
        self.assertEqual(len(stop), 0)

    def test_no_stop_when_nothing_remains(self):
        session, proc = session_for(lambda xml: wrap(rs_xml(
            "CustomerQueryRs", attrs=' iteratorID="{X}" iteratorRemainingCount="0"',
            inner=ret("CustomerRet", ListID="L1"))))
        self.assertEqual(spike.count_target(session, customer_target())["count"], 1)
        self.assertEqual(len(proc.requests), 1)

    def test_txn_target_uses_txnid_and_no_active_status(self):
        session, proc = session_for(lambda xml: wrap(rs_xml(
            "InvoiceQueryRs", attrs=' iteratorRemainingCount="0"',
            inner=ret("InvoiceRet", TxnID=SENTINEL_ID))))
        entry = spike.count_target(session, invoice_target())
        self.assertEqual(entry["count"], 1)
        _tag, element = request_of(proc.requests[0])
        self.assertIsNone(element.find("ActiveStatus"))
        self.assertEqual([e.text for e in element.findall("IncludeRetElement")], ["TxnID"])

    def test_fallback_to_id_count_when_iterator_not_supported(self):
        def responder(xml):
            _tag, element = request_of(xml)
            if element.get("iterator"):
                return wrap(rs_xml("CustomerQueryRs", status=3250, severity="Error",
                                   message="iterator not supported"))
            return wrap(rs_xml("CustomerQueryRs", inner="".join(
                ret("CustomerRet", ListID="L%d" % i) for i in range(5))))
        session, proc = session_for(responder)
        entry = spike.count_target(session, customer_target())
        self.assertEqual(entry["method"], "ids")
        self.assertEqual(entry["count"], 5)
        self.assertEqual(len(proc.requests), 2)
        _tag, plain = request_of(proc.requests[1])
        self.assertIsNone(plain.get("iterator"))
        self.assertIsNone(plain.find("MaxReturned"))
        self.assertEqual([e.text for e in plain.findall("IncludeRetElement")], ["ListID"])

    def test_fallback_when_iterator_request_fails_to_parse(self):
        def responder(xml):
            _tag, element = request_of(xml)
            if element.get("iterator"):
                raise method_error(-2147220480, "QuickBooks found an error when parsing the provided XML text stream.")
            return wrap(rs_xml("CustomerQueryRs", inner=ret("CustomerRet", ListID="L1")))
        session, _proc = session_for(responder)
        entry = spike.count_target(session, customer_target())
        self.assertEqual((entry["method"], entry["count"]), ("ids", 1))

    def test_fallback_when_iterator_is_silently_ignored(self):
        # status 0, one Ret, no iteratorRemainingCount: MaxReturned 1 capped it.
        def responder(xml):
            _tag, element = request_of(xml)
            if element.get("iterator"):
                return wrap(rs_xml("CustomerQueryRs", inner=ret("CustomerRet", ListID="L1")))
            return wrap(rs_xml("CustomerQueryRs", inner="".join(
                ret("CustomerRet", ListID="L%d" % i) for i in range(7))))
        session, _proc = session_for(responder)
        entry = spike.count_target(session, customer_target())
        self.assertEqual((entry["method"], entry["count"]), ("ids", 7))

    def test_status_1_means_zero_not_error(self):
        session, proc = session_for(lambda xml: wrap(rs_xml(
            "CustomerQueryRs", status=1, severity="Info",
            message="A query request did not find a matching object in QuickBooks")))
        entry = spike.count_target(session, customer_target())
        self.assertEqual(entry["count"], 0)
        self.assertEqual(entry["method"], "iterator")
        self.assertEqual(entry["statusCode"], 1)
        self.assertEqual(len(proc.requests), 1)

    def test_both_methods_failing_is_an_error_entry_not_a_crash(self):
        session, _proc = session_for(lambda xml: wrap(rs_xml(
            "CustomerQueryRs", status=3250, severity="Error", message="not available")))
        entry = spike.count_target(session, customer_target())
        self.assertEqual(entry["method"], "error")
        self.assertIsNone(entry["count"])
        self.assertEqual(entry["statusCode"], 3250)
        self.assertEqual(entry["statusMessage"], "not available")

    def test_com_error_on_both_attempts_is_recorded(self):
        def responder(xml):
            raise method_error(-2147220472, "Could not start QuickBooks")
        session, _proc = session_for(responder)
        entry = spike.count_target(session, customer_target())
        self.assertEqual(entry["method"], "error")
        self.assertIn("0x80040408", entry["statusMessage"])


# --- TransactionQuery -------------------------------------------------------

class TransactionTests(unittest.TestCase):
    def test_a_progress_line_is_flushed_as_it_is_printed(self):
        """The window reads the count's progress through a pipe; a line that
        waits in a block buffer arrives minutes late."""
        class Stream(io.StringIO):
            flushed = ""

            def flush(self):
                Stream.flushed = self.getvalue()
        stream = Stream()
        with contextlib.redirect_stdout(stream):
            spike.say_line("12 processed")
        self.assertEqual(Stream.flushed, "12 processed\n")

    def test_aggregation_across_two_iterator_pages(self):
        pages = {
            "Start": wrap(rs_xml(
                "TransactionQueryRs", attrs=' iteratorID="{ABC}" iteratorRemainingCount="2"',
                inner=txn_ret("Invoice", "2026-01-05") + txn_ret("Bill", "2025-12-30")
                + txn_ret("Invoice", "2026-03-01"))),
            "Continue": wrap(rs_xml(
                "TransactionQueryRs", attrs=' iteratorID="{ABC}" iteratorRemainingCount="0"',
                inner=txn_ret("Bill", "2024-07-01") + txn_ret("Check", "2026-02-02"))),
        }
        session, proc = session_for(lambda xml: pages[request_of(xml)[1].get("iterator")])
        said = []
        agg, total, errors = spike.step_transactions(session, 2026, said.append)
        self.assertEqual(errors, [])
        self.assertEqual(total, 5)
        self.assertEqual(agg, {
            "Invoice": {"count": 2, "min_date": "2026-01-05", "max_date": "2026-03-01"},
            "Bill": {"count": 2, "min_date": "2024-07-01", "max_date": "2025-12-30"},
            "Check": {"count": 1, "min_date": "2026-02-02", "max_date": "2026-02-02"},
        })
        self.assertEqual(said, ["3 processed", "5 processed"])
        _t, start = request_of(proc.requests[0])
        _t, cont = request_of(proc.requests[1])
        self.assertEqual(start.findtext("MaxReturned"), "500")
        self.assertEqual([e.text for e in start.findall("IncludeRetElement")], ["TxnType", "TxnDate"])
        self.assertEqual((cont.get("iterator"), cont.get("iteratorID")), ("Continue", "{ABC}"))

    def test_per_year_fallback_when_iterator_unsupported(self):
        def responder(xml):
            _t, element = request_of(xml)
            if element.get("iterator"):
                return wrap(rs_xml("TransactionQueryRs", status=3250, severity="Error", message="no iterator"))
            year = element.findtext("TransactionDateRangeFilter/FromTxnDate")[:4]
            if year == "2024":
                return wrap(rs_xml("TransactionQueryRs", inner=txn_ret("Bill", "2024-07-01")))
            if year == "2026":
                return wrap(rs_xml("TransactionQueryRs", inner=txn_ret("Bill", "2026-05-09") + txn_ret("Check", "2026-02-02")))
            return wrap(rs_xml("TransactionQueryRs", status=1, message="none"))
        session, proc = session_for(responder)
        agg, total, errors = spike.step_transactions(session, 2026, lambda s: None)
        self.assertEqual(errors, [])
        self.assertEqual(total, 3)
        self.assertEqual(agg["Bill"], {"count": 2, "min_date": "2024-07-01", "max_date": "2026-05-09"})
        self.assertEqual(agg["Check"]["count"], 1)
        self.assertEqual(len(proc.requests), 1 + (2026 - 1990 + 1))
        _t, last = request_of(proc.requests[-1])
        self.assertIsNone(last.get("iterator"))
        self.assertEqual(last.findtext("TransactionDateRangeFilter/ToTxnDate"), "2026-12-31")

    def test_stalled_iterator_is_reported_not_looped(self):
        pages = {
            "Start": wrap(rs_xml("TransactionQueryRs", attrs=' iteratorID="{A}" iteratorRemainingCount="9"',
                                 inner=txn_ret("Bill", "2025-01-01"))),
            "Continue": wrap(rs_xml("TransactionQueryRs", attrs=' iteratorID="{A}" iteratorRemainingCount="9"')),
            "Stop": wrap(rs_xml("TransactionQueryRs")),
        }
        session, proc = session_for(lambda xml: pages[request_of(xml)[1].get("iterator")])
        agg, total, errors = spike.step_transactions(session, 2026, lambda s: None)
        self.assertEqual(total, 1)
        self.assertEqual(len(errors), 1)
        # Left early: the iterator is closed (a query; a Stop failure would be ignored).
        _t, stop = request_of(proc.requests[-1])
        self.assertEqual((stop.get("iterator"), stop.get("iteratorID")), ("Stop", "{A}"))

    def test_complete_iteration_sends_no_stop(self):
        pages = {
            "Start": wrap(rs_xml("TransactionQueryRs", attrs=' iteratorID="{A}" iteratorRemainingCount="1"',
                                 inner=txn_ret("Bill", "2025-01-01"))),
            "Continue": wrap(rs_xml("TransactionQueryRs", attrs=' iteratorID="{A}" iteratorRemainingCount="0"',
                                    inner=txn_ret("Bill", "2025-01-02"))),
        }
        session, proc = session_for(lambda xml: pages[request_of(xml)[1].get("iterator")])
        spike.step_transactions(session, 2026, lambda s: None)
        self.assertEqual(len(proc.requests), 2)

    def test_stop_failure_is_ignored_in_transactions(self):
        def responder(xml):
            it = request_of(xml)[1].get("iterator")
            if it == "Stop":
                raise method_error(-2147220480, "gone")
            if it == "Start":
                return wrap(rs_xml("TransactionQueryRs", attrs=' iteratorID="{A}" iteratorRemainingCount="9"',
                                   inner=txn_ret("Bill", "2025-01-01")))
            return wrap(rs_xml("TransactionQueryRs", attrs=' iteratorID="{A}" iteratorRemainingCount="9"'))
        session, _proc = session_for(responder)
        _agg, total, errors = spike.step_transactions(session, 2026, lambda s: None)
        self.assertEqual((total, len(errors)), (1, 1))


# --- connection layer -------------------------------------------------------

class ConnectionTests(unittest.TestCase):
    def test_lifecycle_and_arguments(self):
        proc = FakeProcessor(lambda xml: wrap())
        with qbxml.open_session("13.0", proc) as (session, company_file):
            self.assertEqual(company_file, r"C:\fake\company.qbw")
            session.send(qbxml.envelope("13.0", qbxml.query_body("Host")))
        self.assertEqual(proc.calls, [
            ("OpenConnection2", "", "LedgerFerry", 1),
            ("BeginSession", "", 2),
            ("GetCurrentCompanyFileName", "TICKET-1"),
            ("ProcessRequest", "TICKET-1"),
            ("EndSession", "TICKET-1"),
            ("CloseConnection",),
        ])

    def test_session_is_closed_when_the_body_raises(self):
        proc = FakeProcessor(lambda xml: wrap())
        with self.assertRaises(RuntimeError):
            with qbxml.open_session("13.0", proc):
                raise RuntimeError("boom")
        self.assertEqual([c[0] for c in proc.calls[-2:]], ["EndSession", "CloseConnection"])

    def test_com_error_is_wrapped_with_hresult_and_message(self):
        proc = FakeProcessor(lambda xml: wrap())
        proc.fail["BeginSession"] = method_error(-2147220472, "Could not start QuickBooks")
        with self.assertRaises(qbxml.QBComError) as ctx:
            with qbxml.open_session("13.0", proc):
                pass
        self.assertEqual(ctx.exception.hresult, -2147220472)
        self.assertIn("0x80040408", str(ctx.exception))
        self.assertIn("Could not start QuickBooks", str(ctx.exception))
        self.assertIn("Start QuickBooks", qbxml.hint_for(ctx.exception))
        # No session was begun, so only the connection is closed.
        self.assertEqual(proc.calls[-1], ("CloseConnection",))
        self.assertNotIn("EndSession", [c[0] for c in proc.calls])

    def test_main_exits_nonzero_with_hint_when_connecting_fails(self):
        proc = FakeProcessor(lambda xml: wrap())
        proc.fail["OpenConnection2"] = method_error(-2147220000, "This application is not authorized")
        err, out = io.StringIO(), io.StringIO()
        with temp_dir() as tmp, \
                contextlib.redirect_stderr(err), contextlib.redirect_stdout(out):
            code = spike.main(["--out", os.path.join(tmp, "o.json")], processor=proc)
            self.assertFalse(os.path.exists(os.path.join(tmp, "o.json")))
        self.assertNotEqual(code, 0)
        self.assertIn("hint:", err.getvalue())
        self.assertIn("Integrated Applications", err.getvalue())


# --- end to end with a fake QuickBooks ---------------------------------------

def full_responder(xml):
    _tag, element = request_of(xml)
    rs_tag = element.tag[:-2] + "Rs"
    if element.tag == "HostQueryRq":
        return wrap(rs_xml(rs_tag, inner=(
            "<HostRet><ProductName>QuickBooks Enterprise Solutions 24.0</ProductName>"
            "<MajorVersion>34</MajorVersion><MinorVersion>0</MinorVersion><Country>US</Country>"
            "<SupportedQBXMLVersion>12.0</SupportedQBXMLVersion>"
            "<SupportedQBXMLVersion>13.0</SupportedQBXMLVersion>"
            "<IsAutomaticLogin>false</IsAutomaticLogin><QBFileMode>SingleUser</QBFileMode></HostRet>")))
    if element.tag == "CompanyQueryRq":
        return wrap(rs_xml(rs_tag, inner=(
            "<CompanyRet><IsSampleCompany>false</IsSampleCompany>"
            "<CompanyName>Test Example Co</CompanyName>"
            "<Address><Addr1>%s</Addr1></Address><EIN>SENTINEL_EIN</EIN></CompanyRet>" % SENTINEL_ADDR)))
    if element.tag == "CustomerQueryRq":
        return wrap(rs_xml(rs_tag, attrs=' iteratorID="{C}" iteratorRemainingCount="2"', inner=(
            "<CustomerRet><ListID>%s</ListID><Name>%s</Name></CustomerRet>" % (SENTINEL_ID, SENTINEL_NAME))))
    if element.tag == "TransactionQueryRq":
        return wrap(rs_xml(rs_tag, attrs=' iteratorID="{T}" iteratorRemainingCount="0"', inner=(
            txn_ret("Invoice", "2026-01-05") + txn_ret("Invoice", "2025-02-01"))))
    return wrap(rs_xml(rs_tag, status=1, message="none"))


class EndToEndTests(unittest.TestCase):
    def run_main(self, tmp, responder=full_responder, extra=()):
        company_dir = os.path.join(tmp, "Company Files")
        attach = os.path.join(company_dir, "Sample - Attach")
        os.makedirs(attach)
        os.makedirs(os.path.join(company_dir, "Backups"))
        with open(os.path.join(company_dir, COMPANY_FILE), "wb") as handle:
            handle.write(b"x" * 100)
        with open(os.path.join(attach, SENTINEL_FILE), "wb") as handle:
            handle.write(b"abc")
        with open(os.path.join(attach, "b.txt"), "wb") as handle:
            handle.write(b"defg")
        proc = FakeProcessor(responder)
        proc.company_file = os.path.join(company_dir, COMPANY_FILE)
        out_path = os.path.join(tmp, "res", "out.json")
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = spike.main(["--out", out_path] + list(extra),
                              processor=proc)
        return code, out_path, out.getvalue(), proc

    def test_output_has_only_schema_keys_and_no_record_content(self):
        with temp_dir() as tmp:
            code, out_path, stdout, proc = self.run_main(tmp)
            self.assertEqual(code, 0)
            with open(out_path, encoding="utf-8") as handle:
                text = handle.read()
            result = json.loads(text)

        self.assertLessEqual(set(result), set(spike.SCHEMA))
        self.assertEqual(set(result), set(spike.SCHEMA))
        spike.validate_result(result)  # nested keys too
        for sentinel in (SENTINEL_NAME, SENTINEL_ID, SENTINEL_ADDR, "SENTINEL_EIN", SENTINEL_FILE):
            self.assertNotIn(sentinel, text)
            self.assertNotIn(sentinel, stdout)

        self.assertEqual(result["company_name"], "Test Example Co")
        self.assertEqual(result["host"]["supported_qbxml_versions"], ["12.0", "13.0"])
        self.assertIs(result["host"]["is_automatic_login"], False)
        self.assertEqual(result["counts"]["Customer"]["count"], 3)
        self.assertEqual(result["counts"]["Vendor"]["count"], 0)
        self.assertEqual(result["transactions"]["Invoice"], {
            "count": 2, "min_date": "2025-02-01", "max_date": "2026-01-05"})
        self.assertEqual(result["transactions_total"], 2)
        self.assertEqual(result["company_file"], {"path": COMPANY_FILE, "size_bytes": 100})
        self.assertNotIn(tmp, text)  # no absolute paths anywhere
        self.assertEqual(len(result["attachments_probe"]), 1)
        probe = result["attachments_probe"][0]
        self.assertEqual(probe["path"], "Sample - Attach")
        self.assertEqual((probe["files"], probe["total_bytes"]), (2, 7))
        self.assertEqual(result["errors"], [])
        self.assertEqual(proc.calls[-2:], [("EndSession", "TICKET-1"), ("CloseConnection",)])
        # Console: step names, counts and timings only.
        self.assertIn("[count] Customer: 3 (iterator", stdout)
        self.assertIn("2 processed", stdout)

    def test_per_target_errors_do_not_change_the_exit_code(self):
        def responder(xml):
            _t, element = request_of(xml)
            if element.tag == "VendorQueryRq":
                return wrap(rs_xml("VendorQueryRs", status=3250, severity="Error", message="not available"))
            return full_responder(xml)
        with temp_dir() as tmp:
            code, out_path, _stdout, _proc = self.run_main(tmp, responder)
            with open(out_path, encoding="utf-8") as handle:
                result = json.load(handle)
        self.assertEqual(code, 0)
        self.assertEqual(result["counts"]["Vendor"]["method"], "error")
        self.assertEqual([e["step"] for e in result["errors"]], ["count:Vendor"])

    def test_only_query_requests_ever_reach_the_processor(self):
        with temp_dir() as tmp:
            _code, _out, _stdout, proc = self.run_main(tmp)
        self.assertTrue(proc.requests)
        for xml in proc.requests:
            qbxml.validate_outgoing(xml)
            self.assertTrue(request_of(xml)[0].endswith("QueryRq"))


class WriterTests(unittest.TestCase):
    def good(self):
        return {"tool_version": "1", "counts": {"Customer": {"method": "ids", "count": 1}}}

    def test_unknown_keys_are_refused_at_every_level(self):
        for label, mutate in {
            "top level": lambda r: r.update(customers=[{"name": "x"}]),
            "count entry": lambda r: r["counts"]["Customer"].update(name="x"),
            "host": lambda r: r.update(host={"admin_user": "x"}),
            "error entry": lambda r: r.update(errors=[{"step": "s", "record": "x"}]),
            "non-scalar value": lambda r: r.update(company_name={"a": 1}),
        }.items():
            with self.subTest(label):
                result = self.good()
                mutate(result)
                with temp_dir() as tmp:
                    path = os.path.join(tmp, "o.json")
                    with self.assertRaises(spike.SchemaError):
                        spike.write_result(result, path)
                    self.assertFalse(os.path.exists(path))

    def test_a_trailing_newline_never_passes_a_pattern(self):
        """`$` matches before a trailing newline, so with `$` anchors
        `"Customer\\n"` would be a legal manifest key and `"2026-01-15\\n"` a
        legal date. The three
        patterns are `\\Z`-anchored like qbxml.py's. The break: putting `$`
        back makes every refusal below pass the pattern."""
        for pattern, good, bad in (
                (spike._MAP_KEY_RE, "Customer_1", "Customer_1\n"),
                (spike._DATE_RE, "2026-01-15", "2026-01-15\n"),
                (spike._TXN_TYPE_RE, "Invoice", "Invoice\n")):
            with self.subTest(pattern.pattern):
                self.assertTrue(pattern.match(good))
                self.assertIsNone(pattern.match(bad))
        # And through the writer's own gate, the way a key reaches it.
        result = self.good()
        result["counts"]["Customer\n"] = {"method": "ids", "count": 1}
        with temp_dir() as tmp:
            path = os.path.join(tmp, "o.json")
            with self.assertRaises(spike.SchemaError):
                spike.write_result(result, path)
            self.assertFalse(os.path.exists(path))

    def test_valid_result_is_written(self):
        with temp_dir() as tmp:
            path = os.path.join(tmp, "sub", "o.json")
            spike.write_result(self.good(), path)
            with open(path, encoding="utf-8") as handle:
                self.assertEqual(json.load(handle), self.good())


class AttachmentProbeTests(unittest.TestCase):
    def test_exact_names_only_relative_paths_no_file_names(self):
        with temp_dir() as tmp:
            files_dir = os.path.join(tmp, "Files")
            for name in ("Co - ATTACH", "Docs", "Attach", "Co - Doc",
                         "Images", "Documents", "Attachments", "Other - Attach", "Doctors"):
                os.makedirs(os.path.join(files_dir, name))
            for name, size in (("a.pdf", 10), ("b.pdf", 20)):
                with open(os.path.join(files_dir, "Co - ATTACH", name), "wb") as handle:
                    handle.write(b"x" * size)
            public = os.path.join(tmp, "Public")
            deep = os.path.join(public, "Documents", "Intuit", "QuickBooks", "Company Files", "Attach")
            os.makedirs(deep)
            os.makedirs(os.path.join(public, "Documents", "Intuit", "QuickBooks", "Company Files", "Attachments"))
            with open(os.path.join(deep, "c.pdf"), "wb") as handle:
                handle.write(b"x" * 5)
            found = spike.probe_attachments(os.path.join(files_dir, "Co.qbw"), public)
        by_path = {f["path"]: f for f in found}
        self.assertEqual(set(by_path), {
            "Co - ATTACH", "Docs", "Attach", "Co - Doc",
            "PUBLIC/Documents/Intuit/QuickBooks/Company Files/Attach"})
        self.assertEqual((by_path["Co - ATTACH"]["files"], by_path["Co - ATTACH"]["total_bytes"]), (2, 30))
        pub = by_path["PUBLIC/Documents/Intuit/QuickBooks/Company Files/Attach"]
        self.assertEqual((pub["files"], pub["total_bytes"]), (1, 5))
        for entry in found:
            self.assertEqual(set(entry), {"path", "files", "total_bytes"})
            self.assertNotIn(".pdf", json.dumps(entry))
            self.assertNotIn(tmp, json.dumps(entry))


class RedactionAndTranslateTests(unittest.TestCase):
    def test_quoted_spans_are_redacted_in_status_messages(self):
        # The message carries plain quotes, the way QuickBooks writes one:
        # `rs_xml` XML-escapes it and `parse_response`'s parser un-escapes it
        # again, which is the chain the redaction sits in. (The escaped
        # spelling is pinned in `test_extract.py`'s
        # `test_a_quoted_span_is_redacted_in_both_spellings`.)
        session, _proc = session_for(lambda xml: wrap(rs_xml(
            "CustomerQueryRs", status=3000, severity="Error",
            message='The given object ID "%s" in the field "ListID" '
                    "is invalid; it isn't '%s'" % (SENTINEL_NAME,
                                                   SENTINEL_ID))))
        entry = spike.count_target(session, customer_target())
        self.assertEqual(entry["method"], "error")
        self.assertNotIn(SENTINEL_NAME, entry["statusMessage"])
        self.assertNotIn(SENTINEL_ID, entry["statusMessage"])
        self.assertIn("<redacted>", entry["statusMessage"])
        self.assertIn("isn't", entry["statusMessage"])  # an apostrophe is not a quote

    def test_quoted_spans_are_redacted_in_com_descriptions_and_errors_list(self):
        proc = FakeProcessor(lambda xml: wrap())
        proc.fail["BeginSession"] = method_error(
            -2147220472, 'Could not open "%s" now' % SENTINEL_NAME)
        err = io.StringIO()
        with temp_dir() as tmp, \
                contextlib.redirect_stderr(err), contextlib.redirect_stdout(io.StringIO()):
            code = spike.main(["--out", os.path.join(tmp, "o.json")], processor=proc)
        self.assertNotEqual(code, 0)
        self.assertNotIn(SENTINEL_NAME, err.getvalue())
        self.assertIn("<redacted>", err.getvalue())

        def responder(xml):
            raise method_error(-2147220480, "bad ref 'SENTINEL_NAME_123'")
        session, _p = session_for(responder)
        entry = spike.count_target(session, customer_target())
        self.assertNotIn(SENTINEL_NAME, entry["statusMessage"])
        self.assertIn("0x80040400", entry["statusMessage"])

    def test_company_name_is_not_redacted(self):
        # Quoted-span redaction is for messages only.
        session, _proc = session_for(lambda xml: wrap(rs_xml(
            "CompanyQueryRs", inner='<CompanyRet><CompanyName>"Quoted" Example</CompanyName></CompanyRet>')))
        self.assertEqual(spike.step_company(session), '"Quoted" Example')

    def test_method_call_failure_uses_scode_and_description(self):
        err = qbxml._translate(method_error(-2147220472, "Could not start QuickBooks"))
        self.assertEqual(err.hresult, -2147220472)  # excepinfo scode, not DISP_E_EXCEPTION
        self.assertEqual(err.message, "Could not start QuickBooks")
        self.assertTrue(str(err).startswith("0x80040408"))

    def test_zero_scode_falls_back_to_args_hresult(self):
        err = qbxml._translate(com_error(
            -2147352567, "Exception occurred.", (0, "src", "desc", None, 0, 0), None))
        self.assertEqual((err.hresult, err.message), (-2147352567, "desc"))

    def test_dispatch_failure_shape(self):
        # CO_E_CLASSNOTREG from Dispatch: HRESULT in args[0], no excepinfo.
        err = qbxml._translate(com_error(-2147221005, "Invalid class string", None, None))
        self.assertEqual(err.hresult & 0xFFFFFFFF, 0x800401F3)
        self.assertEqual(err.message, "Invalid class string")
        self.assertIn("not installed", qbxml.hint_for(err))

    def test_non_com_exceptions_are_not_translated(self):
        self.assertIsNone(qbxml._translate(ValueError("x")))

    def test_hints(self):
        for hresult, text, expect in (
            (-2147220454, "Access is not allowed for this application", "Integrated Applications"),
            (-2147220454, "Permission denied by the company file", "Integrated Applications"),
            (0x8004041A - (1 << 32), "whatever", "not authorized"),
            # 0x80040408 also happens when QuickBooks runs elevated and this
            # tool does not: the processor cannot see the running instance.
            (0x80040408 - (1 << 32), "Could not start QuickBooks", "integrity"),
            (0x80040408 - (1 << 32), "Could not start QuickBooks", "administrator"),
        ):
            with self.subTest(text):
                self.assertIn(expect, qbxml.hint_for(qbxml.QBComError(hresult, text)))


class OutputLocationTests(unittest.TestCase):
    def test_unwritable_out_dir_is_found_before_the_session_opens(self):
        with temp_dir() as tmp:
            blocker = os.path.join(tmp, "file-not-dir")
            open(blocker, "w").close()
            fallback = os.path.join(tmp, "results", "fallback.json")
            original = spike._default_out
            spike._default_out = lambda: fallback
            try:
                proc = FakeProcessor(full_responder)
                out = io.StringIO()
                with contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
                    code = spike.main(["--out", os.path.join(blocker, "sub", "o.json")], processor=proc)
                self.assertEqual(code, 0)
                self.assertTrue(os.path.exists(fallback))
                self.assertIn("using", out.getvalue())

                # Both unwritable: non-zero and QuickBooks is never opened.
                spike._default_out = lambda: os.path.join(blocker, "x", "y.json")
                proc2 = FakeProcessor(full_responder)
                with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                    code2 = spike.main(["--out", os.path.join(blocker, "sub", "o.json")], processor=proc2)
                self.assertNotEqual(code2, 0)
                self.assertEqual(proc2.calls, [])
            finally:
                spike._default_out = original

    def test_the_fallback_says_why_it_fell_back(self):
        """When `_dir_writable` fails, the run carries on with a fallback
        and the warning names the cause: the exception's type, never its text,
        which can quote the path."""
        with temp_dir() as tmp:
            blocker = os.path.join(tmp, "file-not-dir")
            open(blocker, "w").close()
            fallback = os.path.join(tmp, "results", "fallback.json")
            original = spike._default_out
            spike._default_out = lambda: fallback
            try:
                out = io.StringIO()
                with contextlib.redirect_stdout(out), contextlib.redirect_stderr(io.StringIO()):
                    code = spike.main(["--out", os.path.join(blocker, "sub", "o.json")],
                                      processor=FakeProcessor(full_responder))
            finally:
                spike._default_out = original
            self.assertEqual(code, 0)
            self.assertRegex(out.getvalue(), r"warning: cannot write to .* \(\w+Error\); using ")
            self.assertEqual(spike._dir_problem(os.path.join(tmp, "ok", "o.json")), None)
            self.assertRegex(spike._dir_problem(os.path.join(blocker, "x", "o.json")), r"^\w+Error$")

    def test_a_non_local_out_path_is_refused_before_the_filesystem_is_touched(self):
        """The last of the four path flags: `--out` is created and
        written, and a UNC or device spelling handed to `os.makedirs` makes
        the Windows SMB client resolve and authenticate to that host, with
        `_dir_problem` absorbing the outcome. Exit 5 like the other flags, no
        COM session, and no filesystem call that names the path. Spelled in
        process (the Bash tool halves backslashes).

        The break: dropping the `out_refusal` call in `main` lets every one
        of these through to `os.makedirs`.
        """
        # A drive letter nothing is mounted on, and a leaf no real folder
        # holds: were the refusal ever dropped, the device spellings below
        # would reach `os.makedirs`, and that must fail (no such drive) and
        # never create anything under a real folder -- an earlier version of
        # this test named a real QuickBooks folder and, with the refusal
        # reverted for the regression proof, wrote a result file there. The
        # fallback output is pointed at a temp directory for the same reason.
        tmp_dir = temp_dir()
        tmp = tmp_dir.__enter__()
        self.addCleanup(tmp_dir.cleanup)
        original_default = spike._default_out
        spike._default_out = lambda: os.path.join(tmp, "fallback.json")
        self.addCleanup(setattr, spike, "_default_out", original_default)
        free =[c for c in "ZYXWVUTSRQPONMLKJIHGFED"
                if not os.path.exists(c + ":\\")]
        if not free:
            self.skipTest("every drive letter is in use")
        letter = free[0]
        forms = {
            "unc": "\\\\qb-no-such-host.invalid\\share\\o.json",
            "unc forward slashes": "//qb-no-such-host.invalid/share/o.json",
            # `abspath` would rewrite these into a local-looking `C:\\??\\...`;
            # only the raw value shows the NT object prefix.
            "nt prefix": "\\??\\UNC\\qb-no-such-host.invalid\\share\\o.json",
            "nt prefix forward": "/??/UNC/qb-no-such-host.invalid/share/o.json",
            "mixed separators": "\\/qb-no-such-host.invalid\\share\\o.json",
            "device": "\\\\?\\%s:\\QB\\o.json" % letter,
            "dot device": "\\\\.\\%s:\\QB\\o.json" % letter,
            "volume guid": "\\\\?\\Volume{00000000-0000-0000-0000-000000000000}\\o.json",
        }
        calls = []
        names = (("makedirs", os), ("exists", os.path), ("isdir", os.path),
                 ("stat", os), ("TemporaryFile", tempfile))
        originals = [(module, name, getattr(module, name)) for name, module in names]

        def watcher_for(original):
            def watcher(path=None, *args, **kwargs):
                calls.append(kwargs.get("dir") if path is None else path)
                return original(path, *args, **kwargs) if path is not None \
                    else original(*args, **kwargs)
            return watcher
        try:
            for label, path in forms.items():
                with self.subTest(label):
                    calls.clear()
                    proc = FakeProcessor(full_responder)
                    for module, name, original in originals:
                        setattr(module, name, watcher_for(original))
                    err = io.StringIO()
                    try:
                        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(err):
                            code = spike.main(["--out", path], processor=proc)
                    finally:
                        for module, name, original in originals:
                            setattr(module, name, original)
                    self.assertEqual(code, 5, err.getvalue())
                    self.assertIn("not a plain local path", err.getvalue())
                    self.assertIn("--out", err.getvalue())
                    self.assertEqual(proc.calls, [])
                    # The leaf and the host are unique to this test, so any
                    # call that names either was made on the refused path.
                    spoken = [c for c in calls if isinstance(c, str)
                              and ("o.json" in c or "qb-no-such-host" in c)]
                    self.assertEqual(spoken, [])
        finally:
            for module, name, original in originals:
                setattr(module, name, original)

    def test_a_plain_local_out_path_is_still_accepted(self):
        with temp_dir() as tmp:
            for path in (os.path.join(tmp, "a", "o.json"),
                         os.path.join(tmp, "b", "o.json").replace("\\", "/")):
                with self.subTest(path[-12:]):
                    self.assertIsNone(spike.out_refusal(path))
                    with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                        code = spike.main(["--out", path], processor=FakeProcessor(full_responder))
                    self.assertEqual(code, 0)
                    self.assertTrue(os.path.exists(path))

    def test_write_failure_after_the_run_falls_back(self):
        with temp_dir() as tmp:
            fallback = os.path.join(tmp, "fb.json")
            first = os.path.join(tmp, "first.json")
            original_write, original_default = spike.write_result, spike._default_out

            def flaky(result, path):
                if path == first:
                    raise OSError("disk full")
                return original_write(result, path)
            spike.write_result, spike._default_out = flaky, lambda: fallback
            try:
                out = io.StringIO()
                with contextlib.redirect_stdout(out):
                    code = spike.main(["--out", first], processor=FakeProcessor(full_responder))
            finally:
                spike.write_result, spike._default_out = original_write, original_default
            self.assertEqual(code, 0)
            self.assertTrue(os.path.exists(fallback))
            self.assertFalse(os.path.exists(first))
            self.assertIn("could not write", out.getvalue())


# --- CLI --------------------------------------------------------------------

class VersionNegotiationTests(unittest.TestCase):
    """The spike must count at the version the extractor extracts at.

    The extractor negotiates the highest version the host reports (for
    example 18.0) and the spike does the same. The counts are the extraction's
    baseline, so a type whose row count or field set differs between versions
    would otherwise surface as a reconciliation mismatch that is not a gap --
    in the one signal an unattended overnight run leaves behind.
    """

    def test_the_highest_supported_version_wins(self):
        # Expected values written out by hand. The third and fourth cases are
        # the ones a lexical max gets wrong ("9.0" > "18.0" as strings).
        cases = (
            (["12.0", "13.0"], "13.0"),
            (["12.0", "13.0", "16.0"], "16.0"),
            (["9.0", "13.0", "18.0"], "18.0"),
            (["9.0", "10.0"], "10.0"),
            (["18.0"], "18.0"),
        )
        for supported, expected in cases:
            with self.subTest(supported):
                self.assertEqual(
                    spike.negotiate_qbxml(
                        {"supported_qbxml_versions": supported}),
                    expected)

    def test_a_pin_wins_over_the_host(self):
        host = {"supported_qbxml_versions": ["13.0", "18.0"]}
        self.assertEqual(spike.negotiate_qbxml(host, "13.0"), "13.0")
        self.assertEqual(spike.negotiate_qbxml(host, "16.0"), "16.0")

    def test_nothing_usable_falls_back_to_the_default(self):
        """A host that could not be read must not stop the run, and must not
        invent a version either."""
        for host in (None, {}, {"supported_qbxml_versions": []},
                     {"supported_qbxml_versions": ["", "abc", "13", "1.0.0"]}):
            with self.subTest(host):
                self.assertEqual(spike.negotiate_qbxml(host),
                                 qbxml.DEFAULT_QBXML)

    def _responder(self, versions):
        def responder(xml):
            _tag, element = request_of(xml)
            if element.tag == "HostQueryRq":
                return wrap(rs_xml("HostQueryRs", inner=(
                    "<HostRet><ProductName>QB</ProductName><Country>US</Country>"
                    + "".join("<SupportedQBXMLVersion>%s</SupportedQBXMLVersion>"
                              % v for v in versions)
                    + "</HostRet>")))
            return full_responder(xml)
        return responder

    def _versions_sent(self, requests):
        """The qbXML version of every outgoing envelope, in order."""
        return [re.search(r'<\?qbxml version="([0-9.]+)"\?>', xml).group(1)
                for xml in requests]

    def test_a_negotiated_run_counts_at_the_hosts_highest_version(self):
        with temp_dir() as tmp:
            code, out_path, stdout, proc = EndToEndTests.run_main(
                self, tmp, self._responder(["12.0", "13.0", "16.0"]))
            with open(out_path, encoding="utf-8") as handle:
                result = json.load(handle)
        self.assertEqual(code, 0)
        self.assertEqual(result["qbxml_version"], "16.0")
        # Null, not "16.0": the file says the version was chosen, not imposed.
        self.assertIsNone(result["qbxml_requested"])
        self.assertIn("[qbxml] 16.0", stdout)
        versions = self._versions_sent(proc.requests)
        # The host query has to go out before the supported list is known, so
        # it is the one request at the bootstrap version; everything after it
        # speaks the negotiated one.
        self.assertEqual(versions[0], qbxml.DEFAULT_QBXML)
        self.assertEqual(set(versions[1:]), {"16.0"})
        # A derived lower bound, not a magic number: the company query plus at
        # least one request per count target all went out at 16.0.
        self.assertGreaterEqual(len(versions), 2 + len(spike.COUNT_TARGETS))

    def test_a_pinned_run_counts_at_the_pinned_version(self):
        with temp_dir() as tmp:
            code, out_path, _stdout, proc = EndToEndTests.run_main(
                self, tmp, self._responder(["13.0", "18.0"]),
                extra=["--qbxml", "12.0"])
            with open(out_path, encoding="utf-8") as handle:
                result = json.load(handle)
        self.assertEqual(code, 0)
        self.assertEqual(result["qbxml_version"], "12.0")
        self.assertEqual(result["qbxml_requested"], "12.0")
        # Every request, the host query included: a pin is not negotiated.
        self.assertEqual(set(self._versions_sent(proc.requests)), {"12.0"})

    def test_the_recorded_version_is_what_was_spoken(self):
        """The result's own `qbxml_version` must describe the requests that
        produced the counts, or the baseline says it is one QuickBooks while
        describing another."""
        with temp_dir() as tmp:
            _code, out_path, _stdout, proc = EndToEndTests.run_main(
                self, tmp, self._responder(["13.0", "18.0"]))
            with open(out_path, encoding="utf-8") as handle:
                result = json.load(handle)
        counting = self._versions_sent(proc.requests)[1:]
        self.assertEqual(set(counting), {result["qbxml_version"]})
        self.assertEqual(result["qbxml_version"], "18.0")


class CliTests(unittest.TestCase):
    def test_the_dry_run_shape_is_the_same_at_every_version(self):
        """The set of requests does not depend on the version.

        The version negotiated with the host is a function of the machine, so
        the dry-run output cannot be compared byte for byte; what it protects
        is asserted here instead: **the set of requests does not depend on
        the version.** The version
        appears only in the processing instruction, so the dry run remains a
        complete, reviewable list of what the tool can send, whatever it
        negotiates.

        The break: anything that makes a request appear, disappear or change
        shape with the version fails this, and so does a new step that is not
        in the count below.
        """
        mark = "<?qbxml VERSION?>"
        base = spike.dry_run_requests("13.0", year=2026)
        # The structure, derived by hand from dry_run_requests' own steps:
        # host + company, two forms per count target (iterator probe and the
        # ID-only fallback), one iterator stop, and four TransactionQuery
        # steps (start, continue, stop, year fallback).
        self.assertEqual(len(base), 2 + 2 * len(spike.COUNT_TARGETS) + 1 + 4)
        for version in ("12.0", "16.0", "18.0"):
            other = spike.dry_run_requests(version, year=2026)
            with self.subTest(version):
                self.assertEqual([label for label, _ in other],
                                 [label for label, _ in base])
                for (label, xml), (_label, baseline) in zip(other, base):
                    self.assertEqual(
                        xml.replace('<?qbxml version="%s"?>' % version, mark),
                        baseline.replace('<?qbxml version="13.0"?>', mark),
                        label)
        # And at every version it is still only allow-listed queries.
        for version in ("13.0", "18.0"):
            for label, xml in spike.dry_run_requests(version, year=2026):
                with self.subTest("%s %s" % (version, label)):
                    qbxml.validate_outgoing(xml)
                    tag, _element = request_of(xml)
                    self.assertTrue(tag.endswith("QueryRq"), tag)
                    self.assertIn(tag, qbxml.ALLOWED_REQUESTS)

    def test_the_dry_run_prints_at_the_default_version(self):
        """It cannot negotiate -- negotiating means asking the host -- so an
        unpinned --dry-run prints at DEFAULT_QBXML and says so in --help."""
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(spike.main(["--dry-run"]), 0)
        self.assertIn('<?qbxml version="%s"?>' % qbxml.DEFAULT_QBXML,
                      out.getvalue())

    def test_dry_run_prints_requests_without_com_or_output_file(self):
        def no_com():
            raise AssertionError("dry run must not touch COM")
        original = qbxml._create_processor
        qbxml._create_processor = no_com
        try:
            out = io.StringIO()
            with temp_dir() as tmp, contextlib.redirect_stdout(out):
                code = spike.main(["--dry-run", "--qbxml", "14.0", "--out", os.path.join(tmp, "x.json")])
                self.assertFalse(os.path.exists(os.path.join(tmp, "x.json")))
        finally:
            qbxml._create_processor = original
        text = out.getvalue()
        self.assertEqual(code, 0)
        self.assertIn("<HostQueryRq/>", text)
        self.assertIn('<CustomerQueryRq iterator="Start"><MaxReturned>1</MaxReturned>'
                      "<ActiveStatus>All</ActiveStatus><IncludeRetElement>ListID</IncludeRetElement>", text)
        self.assertIn('<?qbxml version="14.0"?>', text)
        self.assertIn("<TransactionQueryRq", text)

    def test_pywin32_import_is_lazy(self):
        self.assertNotIn("win32com", spike.__dict__)
        self.assertNotIn("win32com", qbxml.__dict__)

    def test_qbxml_version_is_validated(self):
        with contextlib.redirect_stderr(io.StringIO()):
            for bad in ("13", "abc", "13.00", "1.0.0", "13.0\n"):
                with self.subTest(bad), self.assertRaises(SystemExit):
                    spike.main(["--dry-run", "--qbxml", bad])


class CompanyFileFlagTests(unittest.TestCase):
    """`spike.py --company-file`. Same contract as the extractor's: the
    session's BeginSession names the file (so a closed QuickBooks is started
    on it, unattended), the spelling is refused before any filesystem call,
    and a QuickBooks that has another file open is refused before one request
    is sent."""

    def run_spike(self, tmp, extra, processor=None):
        company_dir = os.path.join(tmp, "Company Files")
        os.makedirs(company_dir, exist_ok=True)
        company = os.path.join(company_dir, COMPANY_FILE)
        with open(company, "wb") as handle:
            handle.write(b"x" * 10)
        proc = processor or FakeProcessor(full_responder)
        if not hasattr(proc, "company_file"):
            proc.company_file = company
        out_path = os.path.join(tmp, "res", "out.json")
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = spike.main(["--out", out_path] + list(extra),
                              processor=proc)
        return code, out_path, err.getvalue(), proc, company

    def begin_args(self, proc):
        return [call[1:] for call in proc.calls if call[0] == "BeginSession"]

    @unittest.skipUnless(sys.platform == "win32", "Windows only")
    def test_the_session_names_the_company_file(self):
        with temp_dir() as tmp:
            company = os.path.join(tmp, "Company Files", COMPANY_FILE)
            code, out_path, err, proc, _company = self.run_spike(
                tmp, ["--company-file", company.replace("\\", "/")])
            wrote = os.path.exists(out_path)
        self.assertEqual(code, 0, err)
        self.assertEqual(self.begin_args(proc)[0][0], company)
        self.assertTrue(wrote)

    def test_without_the_flag_the_session_opens_the_open_file(self):
        with temp_dir() as tmp:
            code, _out, err, proc, _company = self.run_spike(tmp, [])
        self.assertEqual(code, 0, err)
        self.assertEqual(self.begin_args(proc)[0][0], "")

    def test_a_refused_spelling_is_exit_5_with_no_session(self):
        for label, path in {
                "unc": "\\\\qb-no-such-host.invalid\\share\\sample.QBW",
                "unc, forward slashes": "//qb-no-such-host.invalid/share/x.QBW",
                "device": "\\\\?\\C:\\Data\\sample.QBW",
                "relative": "sample.QBW",
                "empty": ""}.items():
            with self.subTest(label), temp_dir() as tmp:
                code, out_path, err, proc, _company = self.run_spike(
                    tmp, ["--company-file", path])
                wrote = os.path.exists(out_path)
            self.assertEqual(code, 5, err)
            self.assertIn("not a plain absolute local path", err)
            self.assertEqual(proc.calls, [])
            self.assertFalse(wrote)

    @unittest.skipUnless(sys.platform == "win32", "Windows only")
    def test_a_missing_file_is_exit_2_before_the_connection(self):
        with temp_dir() as tmp:
            code, _out, err, proc, _company = self.run_spike(
                tmp, ["--company-file", os.path.join(tmp, "nope.QBW")])
        self.assertEqual(code, 2, err)
        self.assertIn("not an existing file", err)
        self.assertEqual(proc.calls, [])

    @unittest.skipUnless(sys.platform == "win32", "Windows only")
    def test_a_different_open_file_is_refused_before_one_request(self):
        with temp_dir() as tmp:
            other = os.path.join(tmp, OTHER_COMPANY_FILE)
            proc = FakeProcessor(full_responder)
            proc.company_file = other
            code, out_path, err, proc, company = self.run_spike(
                tmp, ["--company-file",
                      os.path.join(tmp, "Company Files", COMPANY_FILE)],
                processor=proc)
            wrote = os.path.exists(out_path)
        self.assertEqual(code, 5, err)
        self.assertIn("different company file", err)
        self.assertNotIn("other-company", err)
        self.assertNotIn(company, err)
        self.assertEqual(proc.requests, [])
        self.assertFalse(wrote)
        self.assertEqual([c[0] for c in proc.calls[-2:]],
                         ["EndSession", "CloseConnection"])

    @unittest.skipUnless(sys.platform == "win32", "Windows only")
    def test_both_tries_failing_is_the_existing_open_error(self):
        proc = FakeProcessor(full_responder)
        proc.fail["BeginSession"] = method_error(-2147220472,
                                                 "Could not start QuickBooks")
        with temp_dir() as tmp:
            company = os.path.join(tmp, "Company Files", COMPANY_FILE)
            code, out_path, err, proc, _company = self.run_spike(
                tmp, ["--company-file", company], processor=proc)
            wrote = os.path.exists(out_path)
        self.assertEqual(code, 1, err)
        self.assertEqual([a[0] for a in self.begin_args(proc)], [company, ""])
        self.assertIn("could not talk to QuickBooks", err)
        self.assertIn("never switches the open file", err)
        self.assertFalse(wrote)

    @unittest.skipUnless(sys.platform == "win32", "Windows only")
    def test_a_file_already_open_refuses_the_path_and_opens_for_the_empty_one(
            self):
        """With the file already open, BeginSession(<path>) fails quickly
        ("Could not start QuickBooks.") and BeginSession("") opens that same
        file."""
        class PathRefused(FakeProcessor):
            def BeginSession(self, *args):
                self._call("BeginSession", *args)
                if args[0]:
                    raise method_error(-2147220472,
                                       "Could not start QuickBooks.")
                return "TICKET-1"

        with temp_dir() as tmp:
            company = os.path.join(tmp, "Company Files", COMPANY_FILE)
            code, out_path, err, proc, _company = self.run_spike(
                tmp, ["--company-file", company],
                processor=PathRefused(full_responder))
            wrote = os.path.exists(out_path)
        self.assertEqual(code, 0, err)
        self.assertEqual([a[0] for a in self.begin_args(proc)], [company, ""])
        self.assertTrue(wrote)

    @unittest.skipUnless(sys.platform == "win32", "Windows only")
    def test_the_empty_fallback_that_opens_another_file_is_refused(self):
        class PathRefused(FakeProcessor):
            def BeginSession(self, *args):
                self._call("BeginSession", *args)
                if args[0]:
                    raise method_error(-2147220472,
                                       "Could not start QuickBooks.")
                return "TICKET-1"

        with temp_dir() as tmp:
            proc = PathRefused(full_responder)
            proc.company_file = os.path.join(tmp, OTHER_COMPANY_FILE)
            code, out_path, err, proc, company = self.run_spike(
                tmp, ["--company-file",
                      os.path.join(tmp, "Company Files", COMPANY_FILE)],
                processor=proc)
            wrote = os.path.exists(out_path)
        self.assertEqual(code, 5, err)
        self.assertEqual([a[0] for a in self.begin_args(proc)], [company, ""])
        self.assertIn("different company file", err)
        self.assertNotIn("other-company", err)
        self.assertEqual(proc.requests, [])
        self.assertFalse(wrote)


# --- the QuickBooks background service, read and never changed ---------------

class ServiceStateTests(unittest.TestCase):
    """`qbxml.service_state`: running / stopped / unknown, by hand-derived
    table (winsvc.h: STOPPED 1, START_PENDING 2, STOP_PENDING 3, RUNNING 4,
    CONTINUE_PENDING 5, PAUSE_PENDING 6, PAUSED 7)."""

    def test_only_running_is_running_and_every_settled_state_is_stopped(self):
        """STOPPED and PAUSED are `stopped`; a PENDING state that never
        settles is `pending`, neither running nor stopped."""
        for code, want in {1: "stopped", 2: "pending", 3: "pending",
                           4: "running", 5: "pending", 6: "pending",
                           7: "stopped"}.items():
            with self.subTest(code):
                self.assertEqual(
                    qbxml.service_state(lambda c=code: c, lambda s: None),
                    want)

    def test_anything_that_is_not_a_state_is_unknown_never_stopped(self):
        """A host without the service (OpenService error 1060), access denied,
        a platform without a service manager, a garbled answer: unknown, so
        the host is not refused for it."""
        for label, reader in {
                "service absent": lambda: (_ for _ in ()).throw(
                    OSError("OpenService failed (error 1060)")),
                "access denied": lambda: (_ for _ in ()).throw(
                    PermissionError("denied")),
                "not windows": lambda: (_ for _ in ()).throw(
                    AttributeError("no WinDLL")),
                "any error": lambda: 1 / 0,
                "none": lambda: None,
                "zero": lambda: 0,
                "outside 1..7": lambda: 99,
                "a bool": lambda: True,
                "a string": lambda: "4"}.items():
            with self.subTest(label):
                self.assertEqual(qbxml.service_state(reader), "unknown")

    def test_the_default_reader_asks_for_this_service_and_is_looked_up_late(self):
        asked = []
        previous = qbxml.query_service_state
        qbxml.query_service_state = lambda name: asked.append(name) or 1
        try:
            self.assertEqual(qbxml.service_state(), "stopped")
        finally:
            qbxml.query_service_state = previous
        self.assertEqual(asked, ["QBCFMonitorService"])

    def test_the_refusal_says_what_to_do_and_that_nothing_was_sent(self):
        text = qbxml.service_refusal("stopped")
        for needed in ("QBCFMonitorService", "nothing was sent",
                       "services.msc", "administrator", "restart the PC",
                       "docs/troubleshooting.md: QuickBooks is not ready"):
            self.assertIn(needed, text)
        self.assertIsNone(qbxml.service_refusal("running"))
        self.assertIsNone(qbxml.service_refusal("unknown"))

    def test_a_pending_service_is_waited_for_and_the_final_state_decides(self):
        """Right after boot QBCFMonitorService is START_PENDING for seconds:
        read again, never refused for it. The sleeps are recorded, not slept."""
        for label, (states, want, sleeps) in {
                "start pending then running": ([2, 4], "running", 1),
                "start pending twice then running": ([2, 2, 4], "running", 2),
                "stop pending then stopped": ([3, 1], "stopped", 1),
                "pending then unreadable": ([2, OSError("1060")], "unknown", 1),
                "running at once, no wait": ([4], "running", 0),
                "stopped at once, no wait": ([1], "stopped", 0),
                "paused is stopped, no wait": ([7], "stopped", 0)}.items():
            with self.subTest(label):
                seq = ServiceSeq(*states)
                slept = []
                self.assertEqual(
                    qbxml.service_state(seq, slept.append), want)
                self.assertEqual(slept, [qbxml.SERVICE_PENDING_INTERVAL]
                                 * sleeps)

    def test_a_service_still_pending_after_the_window_is_pending_with_its_word(self):
        for code, word in {2: "starting", 3: "stopping", 5: "continuing",
                           6: "pausing"}.items():
            with self.subTest(word):
                slept = []
                state = qbxml.service_reading(lambda c=code: c, slept.append)
                self.assertEqual(state, ("pending", word))
                # 15 s window at 1 s a read: fifteen waits, then the verdict.
                self.assertEqual(len(slept), 15)
                self.assertEqual(sum(slept), 15.0)

    def test_the_pending_refusal_names_the_state_and_never_says_restart(self):
        text = qbxml.service_refusal("pending", "starting")
        self.assertIn("state: starting", text)
        self.assertIn("nothing was sent", text)
        self.assertIn("run this again", text)
        self.assertNotIn("restart the PC", text)
        self.assertNotIn("Start QBCFMonitorService as an administrator", text)
        # and it refuses only with a state: pending never reads as stopped
        self.assertNotEqual(text, qbxml.service_refusal("stopped"))

    def test_the_helper_only_reads(self):
        """No code path of the helper asks the service manager for anything
        but connect and query-status access, or calls a change function."""
        import inspect
        source = inspect.getsource(qbxml.query_service_state)
        self.assertEqual(qbxml._SC_MANAGER_CONNECT, 0x0001)
        self.assertEqual(qbxml._SERVICE_QUERY_STATUS, 0x0004)
        for forbidden in ("StartService", "ControlService", "ChangeService",
                          "DeleteService", "CreateService", "SERVICE_START",
                          "SERVICE_STOP", "SERVICE_ALL_ACCESS",
                          "SC_MANAGER_ALL_ACCESS"):
            self.assertNotIn(forbidden, source)


class SpikeServiceTests(unittest.TestCase):
    """spike.py: a stopped service refuses before the first COM call."""

    def run_spike(self, tmp, service, processor=None, extra=()):
        proc = processor or FakeProcessor(full_responder)
        out_path = os.path.join(tmp, "res", "out.json")
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = spike.main(["--out", out_path] + list(extra),
                              processor=proc, service=service)
        return code, out.getvalue(), err.getvalue(), proc, out_path

    def test_a_stopped_service_refuses_with_exit_4_before_any_com_call(self):
        seq = ServiceSeq(1)
        with temp_dir() as tmp:
            code, out, err, proc, out_path = self.run_spike(tmp, seq)
            wrote = os.path.exists(out_path)
        self.assertEqual(code, 4, err)
        self.assertEqual(proc.calls, [])
        self.assertFalse(wrote)
        self.assertIn("QBCFMonitorService", err)
        self.assertIn("services.msc", err)
        self.assertIn("administrator", err)
        self.assertEqual(seq.calls, 1)

    def test_a_service_that_is_starting_then_running_proceeds_silently(self):
        del SERVICE_SLEPT[:]
        seq = ServiceSeq(2, 4)
        with temp_dir() as tmp:
            code, out, err, proc, _out_path = self.run_spike(tmp, seq)
        self.assertEqual(code, 0, err)
        self.assertTrue(proc.calls)
        self.assertEqual(seq.calls, 2)
        self.assertEqual(SERVICE_SLEPT, [1.0])
        self.assertNotIn("QBCFMonitorService", out + err)

    def test_a_service_still_starting_refuses_naming_the_state(self):
        del SERVICE_SLEPT[:]
        seq = ServiceSeq(then=2)
        with temp_dir() as tmp:
            code, _out, err, proc, out_path = self.run_spike(tmp, seq)
            wrote = os.path.exists(out_path)
        self.assertEqual(code, 4, err)
        self.assertEqual(proc.calls, [])
        self.assertFalse(wrote)
        self.assertIn("state: starting", err)
        self.assertNotIn("restart the PC", err)
        self.assertEqual(len(SERVICE_SLEPT), 15)

    def test_an_unreadable_state_proceeds_with_one_line(self):
        with temp_dir() as tmp:
            code, out, err, proc, _out_path = self.run_spike(
                tmp, ServiceSeq(OSError("1060")))
        self.assertEqual(code, 0, err)
        self.assertTrue(proc.calls)
        lines = [line for line in out.splitlines()
                 if "QBCFMonitorService" in line]
        self.assertEqual(len(lines), 1)
        self.assertIn("could not be read", lines[0])

    def test_a_running_service_is_silent(self):
        with temp_dir() as tmp:
            code, out, err, proc, _out_path = self.run_spike(
                tmp, ServiceSeq(4))
        self.assertEqual(code, 0, err)
        self.assertTrue(proc.calls)
        self.assertNotIn("QBCFMonitorService", out + err)

    def test_dry_run_connects_to_nothing_and_does_not_read_the_service(self):
        seq = ServiceSeq(1)
        proc = FakeProcessor(full_responder)
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = spike.main(["--dry-run"], processor=proc, service=seq)
        self.assertEqual(code, 0)
        self.assertEqual(seq.calls, 0)
        self.assertEqual(proc.calls, [])

    def test_a_failing_open_names_a_stopped_service(self):
        """The first read says running (the run starts), the open then fails,
        and the re-read says stopped: the failure names it."""
        proc = FakeProcessor(full_responder)
        proc.fail["BeginSession"] = method_error(
            -2147220472, "Could not start QuickBooks.")
        seq = ServiceSeq(4, 1)
        with temp_dir() as tmp:
            code, _out, err, _proc, _path = self.run_spike(tmp, seq, proc)
        self.assertEqual(code, 1)
        self.assertEqual(seq.calls, 2)
        self.assertIn("cause: QBCFMonitorService is stopped", err)

    def test_a_failing_open_names_a_still_pending_service(self):
        """Still starting after the wait at the re-read: named by
        its state, never called stopped."""
        del SERVICE_SLEPT[:]
        proc = FakeProcessor(full_responder)
        proc.fail["BeginSession"] = method_error(
            -2147220472, "Could not start QuickBooks.")
        with temp_dir() as tmp:
            code, _out, err, _proc, _path = self.run_spike(
                tmp, ServiceSeq(4, then=2), proc)
        self.assertEqual(code, 1)
        self.assertEqual(len(SERVICE_SLEPT), 15)
        self.assertIn("cause: QBCFMonitorService is not running "
                      "(state: starting)", err)
        self.assertNotIn("QBCFMonitorService is stopped", err)

    def test_a_failing_open_with_a_running_service_does_not_blame_it(self):
        proc = FakeProcessor(full_responder)
        proc.fail["BeginSession"] = method_error(
            -2147220472, "Could not start QuickBooks.")
        with temp_dir() as tmp:
            code, _out, err, _proc, _path = self.run_spike(
                tmp, ServiceSeq(4, 4), proc)
        self.assertEqual(code, 1)
        self.assertNotIn("QBCFMonitorService", err)

    def test_the_company_file_hint_names_the_logs_to_read(self):
        """The hint under a failed open of a named company file
        says where the cause is, instead of leaving it to a guess."""
        for needed in (r"C:\ProgramData\Intuit\QuickBooks\qbsdklog.txt",
                       r"%LOCALAPPDATA%\Intuit\QuickBooks\Log\<version>\QBWin.log",
                       "Windows event log", "QBCFMonitorService"):
            self.assertIn(needed, qbxml.COMPANY_FILE_OPEN_HINT)
        proc = FakeProcessor(full_responder)
        proc.fail["BeginSession"] = method_error(
            -2147220472, "Could not start QuickBooks.")
        with temp_dir() as tmp:
            company = os.path.join(tmp, COMPANY_FILE)
            with open(company, "wb") as handle:
                handle.write(b"x")
            code, _out, err, _proc, _path = self.run_spike(
                tmp, ServiceSeq(4, 4), proc,
                extra=["--company-file", company])
        self.assertEqual(code, 1)
        self.assertIn("qbsdklog.txt", err)
        self.assertIn("QBWin.log", err)


class NoRealCompanyFileTests(unittest.TestCase):
    """The guard that keeps a `.QBW` off the disk. Every way a test
    could create one must fail the test that did it, and must leave nothing
    behind for QBCFMonitorService to react to."""

    NAMES = ("sample.QBW", "SAMPLE.qbw", "sample.QBW.ND", "x.Qbw.dsn")

    def test_every_way_to_create_one_is_refused_and_creates_nothing(self):
        with temp_dir() as tmp:
            source = os.path.join(tmp, "source.bin")
            with open(source, "wb") as handle:
                handle.write(b"x")
            for name in self.NAMES:
                path = os.path.join(tmp, name)
                with self.subTest(name):
                    for how, create in {
                            "open w": lambda p: open(p, "wb"),
                            "open x": lambda p: open(p, "x"),
                            "open a+": lambda p: open(p, "a+"),
                            "io.open": lambda p: io.open(p, "wb"),
                            "os.open": lambda p: os.open(
                                p, os.O_CREAT | os.O_WRONLY),
                            "write_bytes": lambda p: pathlib.Path(
                                p).write_bytes(b"x"),
                            "touch": lambda p: pathlib.Path(p).touch(),
                            "shutil.copyfile": lambda p: shutil.copyfile(
                                source, p),
                            "os.rename": lambda p: os.rename(source, p),
                            "os.replace": lambda p: os.replace(source, p),
                            "os.rename kwargs": lambda p: os.rename(
                                src=source, dst=p),
                            "shutil.copy2": lambda p: shutil.copy2(source, p),
                            "shutil.copy": lambda p: shutil.copy(source, p),
                            "shutil.move": lambda p: shutil.move(source, p),
                            "os.mkdir": lambda p: os.mkdir(p),
                            "os.makedirs": lambda p: os.makedirs(p),
                            "_io.open": lambda p: _io.open(p, "wb"),
                            "io.FileIO": lambda p: io.FileIO(p, "w"),
                            "NamedTemporaryFile": lambda p: (
                                tempfile.NamedTemporaryFile(
                                    dir=os.path.dirname(p),
                                    suffix=os.path.basename(p))),
                            "mkdtemp": lambda p: tempfile.mkdtemp(
                                dir=os.path.dirname(p),
                                suffix=os.path.basename(p)),
                            }.items():
                        with self.subTest(how), \
                                self.assertRaises(AssertionError) as caught:
                            create(path)
                        self.assertIn("company-file name",
                                      str(caught.exception))
            self.assertEqual(os.listdir(tmp), ["source.bin"])

    def test_a_child_process_naming_one_is_refused_before_it_starts(self):
        with self.assertRaises(AssertionError):
            subprocess.run([sys.executable, "-I", "-c", "pass", "x.QBW"])
        with self.assertRaises(AssertionError):
            subprocess.run("echo sample.qbw", shell=True)
        done = subprocess.run([sys.executable, "-I", "-c", "pass"])
        self.assertEqual(done.returncode, 0)

    def test_the_backstop_names_what_the_hooks_cannot_see(self):
        """A name a hook never saw (a child process, ctypes) still fails the
        test that owned the temp directory. Nothing real is created: the
        scan is driven through its `walk` seam and the module's own scan is
        replaced for the directory block."""
        fake_tree = [("top", ["Sub.QBW"], ["a.txt", "sample.QBW.ND"]),
                     ("top\\Sub.QBW", [], ["ok.company"])]
        self.assertEqual(
            company_file_names_under("top", walk=lambda _d: fake_tree),
            ["Sub.QBW", "sample.QBW.ND"])
        self.assertEqual(company_file_names_under(
            "top", walk=lambda _d: [("top", [], ["sample.company"])]), [])
        module = sys.modules[__name__]
        with patched_attr(module, "company_file_names_under",
                          lambda _directory: ["sample.QBW"]):
            with self.assertRaises(AssertionError) as caught:
                with temp_dir():
                    pass
        self.assertIn("sample.QBW", str(caught.exception))

    def test_a_name_without_the_extension_is_not_in_the_way(self):
        with temp_dir() as tmp:
            for name in (COMPANY_FILE, OTHER_COMPANY_FILE):
                path = os.path.join(tmp, name)
                with open(path, "wb") as handle:
                    handle.write(b"x")
                self.assertEqual(os.path.getsize(path), 1)

    def test_reading_or_probing_a_missing_one_is_not_refused(self):
        with temp_dir() as tmp:
            path = os.path.join(tmp, "sample.QBW")
            self.assertFalse(os.path.exists(path))
            with self.assertRaises(FileNotFoundError):
                open(path, "rb")

    def test_the_classifier_reads_the_last_component_only(self):
        self.assertTrue(real_company_file_name(r"C:\Data\Sample.QbW"))
        self.assertTrue(real_company_file_name(b"sample.QBW.ND"))
        self.assertFalse(real_company_file_name(r"C:\Data.QBW\sample.company"))
        self.assertFalse(real_company_file_name(3))


class TemporaryDirectoryTests(unittest.TestCase):
    """A file QuickBooks' DB manager holds open must never fail a test at
    cleanup. The helper is what every test that needs a temporary directory
    stands on."""

    @unittest.skipUnless(sys.platform == "win32", "Windows only")
    def test_a_held_file_whose_chmod_is_refused_does_not_fail_the_cleanup(self):
        import ctypes
        from ctypes import wintypes
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel32.CreateFileW.restype = wintypes.HANDLE
        kernel32.CreateFileW.argtypes = [
            wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
            wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        refused = PermissionError(13, "held", None, 32)

        def chmod_refused(path):
            raise refused

        held = None
        folder = None
        try:
            with patched_attr(tempfile, "_resetperms", chmod_refused):
                with temp_dir() as tmp:
                    folder = tmp
                    path = os.path.join(tmp, "held.nd")
                    with open(path, "wb") as handle:
                        handle.write(b"x")
                    # Open with no sharing, as the DB manager does for a
                    # moment: the unlink fails, then the stdlib's chmod.
                    held = kernel32.CreateFileW(path, 0xC0000000, 0, None, 3,
                                                0x80, None)
                    self.assertNotIn(held, (None, ctypes.c_void_p(-1).value))
            # Reached: the cleanup did not raise.
        finally:
            if held not in (None, ctypes.c_void_p(-1).value):
                kernel32.CloseHandle(held)
            if folder:
                shutil.rmtree(folder, ignore_errors=True)


@contextlib.contextmanager
def patched_attr(owner, name, value):
    """`owner.name` replaced for the block (a name a test may not own)."""
    previous = getattr(owner, name)
    setattr(owner, name, value)
    try:
        yield
    finally:
        setattr(owner, name, previous)


if __name__ == "__main__":
    unittest.main()
