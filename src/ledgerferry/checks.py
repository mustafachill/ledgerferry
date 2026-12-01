"""The environment check behind `ledgerferry check` and the window's Check
button.

Read-only, and it opens no company-file session: nothing here creates the
QuickBooks request processor (creating it can start QuickBooks), sends a
request, or changes a service. It reads the registry, the state of the
QuickBooks background service, the list of running processes and their
Windows integrity levels, and, when a company file is named, its spelling
and whether it exists.

Each check answers one `CheckResult(status, name, detail)`: `status` is
`OK`, `WARN` or `FAIL`, `detail` one plain-English line that says what was
found and what to do about it. Any FAIL means the environment is not ready
(exit 4, `qbxml.ENVIRONMENT_REFUSED`); WARN is worth reading but does not
stop a run.

Every probe is a keyword seam of `run_checks`, so the suite drives each
answer without Windows, the registry or QuickBooks.
"""

import collections
import importlib
import os
import struct
import sys

from ledgerferry import qbxml

OK = "OK"
WARN = "WARN"
FAIL = "FAIL"
STATUSES = (OK, WARN, FAIL)

PROGID = "QBXMLRP2.RequestProcessor"
QBW_EXTENSION = ".qbw"

CheckResult = collections.namedtuple("CheckResult", "status name detail")


def format_line(result):
    """`OK    name: detail` -- the status padded so the names line up."""
    return "%-4s  %s: %s" % (result.status, result.name, result.detail)


def exit_code(results):
    """4 when any check failed, else 0."""
    if any(result.status == FAIL for result in results):
        return qbxml.ENVIRONMENT_REFUSED
    return 0


# ---------------------------------------------------------------------------
# The probes (the real ones; each is replaced in the suite)
# ---------------------------------------------------------------------------

def pointer_bits():
    """The width of this process's pointers: 64 for a 64-bit Python."""
    return struct.calcsize("P") * 8


def pywin32_available():
    """True when `win32com.client` imports. Importing it creates no COM
    object; the extraction cannot talk to QuickBooks without it."""
    try:
        importlib.import_module("win32com.client")
    except Exception:
        return False
    return True


def registered_server(view_64):
    """The server file registered for `QBXMLRP2.RequestProcessor` in one
    registry view (`view_64` True: the 64-bit view, False: the 32-bit one),
    or None when the ProgID or its CLSID is not registered there.

    Registry reads only: the class is looked up, never instantiated, because
    creating the request processor may start QuickBooks.
    """
    import winreg
    access = winreg.KEY_READ | (winreg.KEY_WOW64_64KEY if view_64
                                else winreg.KEY_WOW64_32KEY)
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, PROGID + "\\CLSID", 0,
                            access) as key:
            clsid = winreg.QueryValue(key, None)
    except OSError:
        return None
    if not clsid:
        return None
    for server in ("InprocServer32", "LocalServer32"):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT,
                                "CLSID\\%s\\%s" % (clsid, server), 0,
                                access) as key:
                value, _kind = winreg.QueryValueEx(key, "")
        except OSError:
            continue
        if value:
            return os.path.expandvars(str(value).strip().strip('"'))
    return ""


def _probe_integrity():
    from ledgerferry import extract
    return extract.integrity_probe()


def _integrity_mismatch(probe):
    from ledgerferry import extract
    return extract.integrity_mismatch(probe)


# ---------------------------------------------------------------------------
# The checks
# ---------------------------------------------------------------------------

def check_platform(platform):
    if platform == "win32":
        return CheckResult(OK, "Windows", "running on Windows")
    return CheckResult(FAIL, "Windows",
                       "this is %s; QuickBooks Desktop and its SDK run on "
                       "Windows only. Run LedgerFerry on the Windows PC where "
                       "QuickBooks is installed." % platform)


def check_bits(bits):
    if bits == 64:
        return CheckResult(OK, "64-bit", "this is a 64-bit process")
    return CheckResult(FAIL, "64-bit",
                       "this is a %d-bit process. LedgerFerry talks to the "
                       "64-bit QuickBooks SDK request processor; install and "
                       "run a 64-bit Python (or the LedgerFerry download)."
                       % bits)


def check_pywin32(available):
    if available:
        return CheckResult(OK, "pywin32", "the Windows COM bridge is installed")
    return CheckResult(FAIL, "pywin32",
                       "the Windows COM bridge (pywin32) is not installed, so "
                       "LedgerFerry cannot talk to QuickBooks. Install it "
                       "(pip install pywin32) or use the LedgerFerry download, "
                       "which includes it.")


def check_request_processor(server_64, server_32, exists=os.path.isfile):
    """The SDK request processor's registration, seen from a 64-bit
    process. `server_64`/`server_32` are `registered_server`'s answers."""
    name = "QuickBooks SDK"
    if server_64:
        if exists(server_64):
            return CheckResult(OK, name,
                               "the request processor %s is registered"
                               % PROGID)
        return CheckResult(FAIL, name,
                           "%s is registered but its file is missing. Repair "
                           "or reinstall QuickBooks Desktop (it installs the "
                           "SDK request processor)." % PROGID)
    if server_64 == "":
        return CheckResult(FAIL, name,
                           "%s is registered without a server file. Repair "
                           "or reinstall QuickBooks Desktop." % PROGID)
    if server_32:
        return CheckResult(FAIL, name,
                           "%s is registered for 32-bit programs only. "
                           "LedgerFerry needs the 64-bit request processor "
                           "that QuickBooks Desktop 2022 and later install; "
                           "install or repair a current QuickBooks Desktop."
                           % PROGID)
    return CheckResult(FAIL, name,
                       "%s is not registered: QuickBooks Desktop (which "
                       "installs the SDK request processor) is not installed "
                       "on this PC. Install QuickBooks Desktop, open the "
                       "company file once, then run this again." % PROGID)


def check_service(service=None):
    """QBCFMonitorService, read through `qbxml.service_preflight` (which
    waits out a service that is still starting). `service` is its reader
    seam."""
    name = "QuickBooks service"
    refusal, note = qbxml.service_preflight(service)
    if refusal:
        return CheckResult(FAIL, name, refusal)
    if note:
        return CheckResult(WARN, name,
                           "the state of %s could not be read (absent, access "
                           "denied or not Windows), so it was not checked. A "
                           "run continues without it." % qbxml.QBCF_SERVICE)
    return CheckResult(OK, name, "%s is running" % qbxml.QBCF_SERVICE)


def _level_word(own):
    level, elevated = own
    return "0x%X, %s" % (level, {True: "elevated", False: "not elevated"}
                         .get(elevated, "elevation unknown"))


def check_quickbooks(probe, mismatch):
    """Whether QuickBooks runs and at what integrity level. `probe` is
    `extract.integrity_probe()`'s answer, `mismatch` its
    `extract.integrity_mismatch()` message (None when the levels agree)."""
    name = "QuickBooks"
    if mismatch:
        return CheckResult(FAIL, name, mismatch)
    running = probe.get("quickbooks") or []
    if not running:
        return CheckResult(WARN, name,
                           "QuickBooks is not running. The first run on this "
                           "PC (and the first after installing a new "
                           "LedgerFerry) needs QuickBooks open, logged in as "
                           "Admin, with the company file open in single-user "
                           "mode, so you can allow LedgerFerry in QuickBooks' "
                           "permission dialog (choose 'Yes, always allow "
                           "access; even when my QuickBooks isn't running'). "
                           "After that, a named company file is opened in "
                           "the background. Do not start QuickBooks 'as "
                           "administrator'.")
    own = probe.get("own")
    return CheckResult(OK, name,
                       "QuickBooks is running (%d process%s) at the same "
                       "Windows integrity level as LedgerFerry (%s)"
                       % (len(running), "" if len(running) == 1 else "es",
                          _level_word(own) if own else "unknown"))


def check_company_file(path, problem=None):
    """A named company file: a plain local spelling (judged before any
    filesystem call), the `.QBW` extension, and that it exists."""
    name = "Company file"
    spelled, refusal = qbxml.company_file_spelling(path)
    if refusal:
        return CheckResult(FAIL, name, refusal)
    if os.path.splitext(spelled)[1].lower() != QBW_EXTENSION:
        return CheckResult(FAIL, name,
                           "%s is not a QuickBooks company file: it must end "
                           "in .QBW. Choose the company file itself, not a "
                           "backup (.QBB) or portable (.QBM) file; restore "
                           "those in QuickBooks first." % spelled)
    if (problem or qbxml.company_file_exists_problem)(spelled):
        return CheckResult(FAIL, name,
                           "%s does not exist or is not a file. Check the "
                           "path." % spelled)
    return CheckResult(OK, name, "%s exists" % spelled)


def check_output_folder(folder, environ=None):
    """Where the extract would be written: a WARN when that is inside a
    OneDrive folder (`paths.onedrive_folder`), whose client uploads what is
    written there. Lexical only; the folder need not exist yet."""
    from ledgerferry import paths
    name = "Output folder"
    cloud = paths.onedrive_folder(folder, environ)
    if cloud:
        return CheckResult(WARN, name,
                           "%s is inside the OneDrive folder %s, so the "
                           "extract (every record of the company file) would "
                           "be uploaded to the cloud. Choose an output folder "
                           "outside OneDrive (or set %s to one)."
                           % (folder, cloud, paths.HOME_ENV))
    return CheckResult(OK, name, "%s is not in a OneDrive folder" % folder)


def run_checks(company_file=None, *, output_folder=None, platform=None,
               bits=None, pywin32=None, registry=None, service=None,
               probe=None, mismatch=None, file_exists=None,
               company_problem=None, environ=None):
    """Every check, in the order the lines print. `output_folder`, when
    given, adds the output folder check (`check_output_folder`). The other
    keyword arguments are test seams; None is the real probe:

      platform        `sys.platform`
      bits            `pointer_bits()`
      pywin32         `pywin32_available()`
      registry        callable(view_64) -> server path, "" or None
      service         the QBCFMonitorService state reader (qbxml's seam)
      probe           callable() -> `extract.integrity_probe()`'s dict
      mismatch        callable(probe) -> message or None
      file_exists     callable(path) -> bool, for the registered server file
      company_problem callable(path) -> message or None, for the company file
      environ         the environment the OneDrive folders are read from

    On a platform other than Windows only the platform check runs: every
    other probe is a Windows API.
    """
    results = [check_platform(sys.platform if platform is None else platform)]
    if results[0].status == FAIL:
        return results
    results.append(check_bits(pointer_bits() if bits is None else bits))
    results.append(check_pywin32(pywin32_available() if pywin32 is None
                                 else pywin32))
    read = registry or registered_server
    results.append(check_request_processor(
        read(True), read(False), exists=file_exists or os.path.isfile))
    results.append(check_service(service))
    found = (probe or _probe_integrity)()
    results.append(check_quickbooks(
        found, (mismatch or _integrity_mismatch)(found)))
    if company_file is not None:
        results.append(check_company_file(company_file,
                                          problem=company_problem))
    if output_folder is not None:
        results.append(check_output_folder(output_folder, environ))
    return results
