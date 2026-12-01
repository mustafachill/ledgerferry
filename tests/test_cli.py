"""Tests of the `ledgerferry` command line and the environment check.

No QuickBooks, no COM: the tools' `main()`s are replaced where a test needs a
run, and every probe of `checks.run_checks` is a seam. Run from the
repository root:

    py -3.12 -m unittest tests.test_cli
"""

import contextlib
import io
import json
import os
import shutil
import sys
import tempfile
import unittest
from unittest import mock

from ledgerferry import checks, cli, csv_export, extract, paths, qbxml, spike


def run_cli(argv):
    """(exit code, stdout, stderr) of `cli.main(argv)`."""
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = cli.main(argv)
    return code, out.getvalue(), err.getvalue()


def write_records(root, type_name="Customer", count=1):
    folder = os.path.join(root, "json")
    os.makedirs(folder, exist_ok=True)
    with open(os.path.join(folder, type_name + ".ndjson"), "w",
              encoding="utf-8") as handle:
        for number in range(count):
            handle.write(json.dumps({
                "ret": type_name + "Ret",
                "data": {"ListID": "ID-%d" % number,
                         "Name": "Example Co %d" % number}}) + "\n")


def no_debug():
    return mock.patch.dict(os.environ, {cli.DEBUG_ENV: ""})


class ExtractThenCsvTest(unittest.TestCase):
    def setUp(self):
        self.base = tempfile.mkdtemp(prefix="lf-cli-")
        self.addCleanup(shutil.rmtree, self.base, ignore_errors=True)
        self.root = os.path.join(self.base, "root")
        self.calls = []

    def fake_main(self, code, records=True, root=None):
        def main(argv=None, **_kwargs):
            self.calls.append(list(argv))
            if records:
                write_records(root or self.root, count=2)
            return code
        return mock.patch.object(extract, "main", side_effect=main)

    def summary(self, root=None):
        with open(os.path.join(root or self.root, "csv", "summary.json"),
                  encoding="utf-8") as handle:
            return json.load(handle)

    def test_success_writes_csv_and_summary_and_keeps_zero(self):
        with self.fake_main(0):
            code, out, _err = run_cli(["extract", "--out", self.root])
        self.assertEqual(code, 0)
        self.assertEqual(self.calls, [["--out", self.root]])
        self.assertTrue(os.path.isfile(
            os.path.join(self.root, "csv", "Customer.csv")))
        self.assertEqual(self.summary()["files"], {"csv/Customer.csv": 2})
        self.assertIn("csv: 1 files, 2 rows", out)

    def test_no_csv_is_stripped_and_skips_the_export(self):
        with self.fake_main(0):
            code, _out, _err = run_cli(["extract", "--no-csv", "--out",
                                        self.root])
        self.assertEqual(code, 0)
        self.assertEqual(self.calls, [["--out", self.root]])
        self.assertFalse(os.path.exists(os.path.join(self.root, "csv")))

    def test_exit_one_still_exports_and_stays_one(self):
        with self.fake_main(1):
            code, _out, _err = run_cli(["extract", "--out", self.root])
        self.assertEqual(code, 1)
        self.assertEqual(self.summary()["files"], {"csv/Customer.csv": 2})

    def test_refusal_codes_never_export(self):
        for code in (2, 3, 4, 5):
            with self.subTest(code=code), self.fake_main(code), \
                    mock.patch.object(cli, "export_csv") as export:
                self.assertEqual(
                    run_cli(["extract", "--out", self.root])[0], code)
                export.assert_not_called()

    def bad_input(self):
        # A json/ file name the exporter refuses: the CSV step fails.
        folder = os.path.join(self.root, "json")
        os.makedirs(folder, exist_ok=True)
        with open(os.path.join(folder, "bad-name.ndjson"), "w",
                  encoding="utf-8") as handle:
            handle.write("")

    def test_csv_failure_turns_zero_into_one_with_a_clear_line(self):
        self.bad_input()
        with self.fake_main(0):
            code, _out, err = run_cli(["extract", "--out", self.root])
        self.assertEqual(code, 1)
        self.assertIn("the CSV export failed", err)
        self.assertIn("only the CSV export failed", err)
        self.assertIn("ledgerferry csv %s" % os.path.abspath(self.root), err)

    def test_csv_failure_never_turns_one_into_zero(self):
        self.bad_input()
        with self.fake_main(1):
            code, _out, err = run_cli(["extract", "--out", self.root])
        self.assertEqual(code, 1)
        self.assertNotIn("only the CSV export failed", err)

    def test_resume_root_is_exported(self):
        with self.fake_main(0):
            code, _out, _err = run_cli(["extract", "--resume", self.root])
        self.assertEqual(code, 0)
        self.assertEqual(self.summary()["files"], {"csv/Customer.csv": 2})

    def test_out_equals_spelling_is_read_by_the_tools_own_parser(self):
        with self.fake_main(0):
            code, _out, _err = run_cli(["extract", "--out=" + self.root])
        self.assertEqual(code, 0)
        self.assertEqual(self.summary()["files"], {"csv/Customer.csv": 2})

    def test_default_root_is_the_new_directory_under_the_parent(self):
        parent = paths.default_extract_parent()
        os.makedirs(parent, exist_ok=True)
        older = os.path.join(parent, "20200101-000000")
        write_records(older)
        new = os.path.join(parent, "20991231-235959")
        self.addCleanup(shutil.rmtree, older, ignore_errors=True)
        self.addCleanup(shutil.rmtree, new, ignore_errors=True)
        with self.fake_main(0, root=new):
            code, _out, _err = run_cli(["extract"])
        self.assertEqual(code, 0)
        self.assertEqual(self.summary(new)["files"], {"csv/Customer.csv": 2})
        self.assertFalse(os.path.exists(os.path.join(older, "csv")))

    def test_dry_run_exports_nothing(self):
        with self.fake_main(0, records=False), \
                mock.patch.object(cli, "export_csv") as export:
            code, _out, _err = run_cli(["extract", "--dry-run"])
        self.assertEqual(code, 0)
        export.assert_not_called()

    def test_reports_passes_reports_only_and_exports_the_root(self):
        write_records(self.root)
        with self.fake_main(0, records=False):
            code, _out, _err = run_cli(["reports", self.root, "--no-csv"])
        self.assertEqual(code, 0)
        self.assertEqual(self.calls, [["--reports-only", self.root]])
        self.assertFalse(os.path.exists(os.path.join(self.root, "csv")))
        with self.fake_main(0, records=False):
            code, _out, _err = run_cli(["reports", self.root])
        self.assertEqual(code, 0)
        self.assertEqual(self.summary()["files"], {"csv/Customer.csv": 1})

    def test_reports_dry_run_exports_nothing(self):
        write_records(self.root)
        with self.fake_main(0, records=False):
            code, _out, _err = run_cli(["reports", self.root, "--dry-run"])
        self.assertEqual(code, 0)
        self.assertEqual(self.calls,
                         [["--reports-only", self.root, "--dry-run"]])
        self.assertFalse(os.path.exists(os.path.join(self.root, "csv")))

    def test_reports_without_root_is_a_usage_error(self):
        self.assertEqual(run_cli(["reports"])[0], 2)
        self.assertEqual(run_cli(["reports", "--no-csv"])[0], 2)


class CsvCommandTest(unittest.TestCase):
    def setUp(self):
        self.root = tempfile.mkdtemp(prefix="lf-cli-csv-")
        self.addCleanup(shutil.rmtree, self.root, ignore_errors=True)

    def test_writes_csv_and_summary(self):
        write_records(self.root, count=3)
        code, _out, _err = run_cli(["csv", self.root])
        self.assertEqual(code, 0)
        with open(os.path.join(self.root, "csv", "summary.json"),
                  encoding="utf-8") as handle:
            self.assertEqual(json.load(handle)["files"],
                             {"csv/Customer.csv": 3})

    def test_a_folder_that_is_not_a_root_is_refused(self):
        code, _out, err = run_cli(["csv", self.root])
        self.assertEqual(code, 2)
        self.assertIn("not an extract root", err)

    def test_unc_and_device_spellings_are_refused_before_any_probe(self):
        with mock.patch.object(csv_export, "export_root") as export:
            for path in ("\\\\host\\share\\root", "//host/share/root",
                         "\\\\?\\C:\\root"):
                with self.subTest(path=path):
                    self.assertEqual(run_cli(["csv", path])[0], 5)
            export.assert_not_called()

    def test_missing_root_argument(self):
        self.assertEqual(run_cli(["csv"])[0], 2)


class GuardTest(unittest.TestCase):
    def test_value_error_from_extract_is_one_line_and_exit_two(self):
        with no_debug(), mock.patch.object(
                extract, "main", side_effect=ValueError("bad slice label")):
            code, _out, err = run_cli(["extract", "--no-csv"])
        self.assertEqual(code, 2)
        self.assertEqual(err, "ledgerferry: bad slice label\n")

    def test_value_error_from_count_is_exit_two(self):
        with no_debug(), mock.patch.object(
                spike, "main", side_effect=ValueError("bad label")):
            code, _out, err = run_cli(["count"])
        self.assertEqual(code, 2)
        self.assertNotIn("Traceback", err)

    def test_quoted_text_in_a_message_is_redacted(self):
        with no_debug(), mock.patch.object(
                extract, "main",
                side_effect=ValueError('no such name "Example Co"')):
            _code, _out, err = run_cli(["extract", "--no-csv"])
        self.assertNotIn("Example Co", err)

    def test_bad_data_mid_run_is_a_failed_run_not_bad_options(self):
        try:
            json.loads("{not json")
        except json.JSONDecodeError as exc:
            decode = exc
        undecodable = UnicodeDecodeError("utf-8", b"\xff", 0, 1,
                                         "invalid start byte")
        # A path that a code page cannot print is not a usage error either.
        unprintable = UnicodeEncodeError("charmap", "\u0141", 0, 1,
                                         "character maps to <undefined>")
        for exc in (decode, undecodable, unprintable):
            with self.subTest(exc=type(exc).__name__), no_debug(), \
                    mock.patch.object(extract, "main", side_effect=exc):
                code, _out, err = run_cli(["extract", "--no-csv"])
            self.assertEqual(code, 1)
            lines = err.splitlines()
            self.assertEqual(len(lines), 2)
            self.assertTrue(lines[0].startswith(
                "ledgerferry: error while running (%s: "
                % type(exc).__name__))
            self.assertEqual(
                lines[1], "ledgerferry: run with LEDGERFERRY_DEBUG=1 for details")

    def test_other_exception_is_one_line_plus_the_debug_hint(self):
        with no_debug(), mock.patch.object(
                extract, "main", side_effect=RuntimeError("boom")):
            code, _out, err = run_cli(["extract", "--no-csv"])
        self.assertEqual(code, 1)
        self.assertEqual(err.splitlines(), [
            "ledgerferry: unexpected error (RuntimeError: boom)",
            "ledgerferry: run with LEDGERFERRY_DEBUG=1 for details"])

    def test_debug_lets_the_exception_through(self):
        with mock.patch.dict(os.environ, {cli.DEBUG_ENV: "1"}), \
                mock.patch.object(extract, "main",
                                  side_effect=RuntimeError("boom")):
            with self.assertRaises(RuntimeError):
                run_cli(["extract", "--no-csv"])
            with mock.patch.object(extract, "main",
                                   side_effect=ValueError("bad")):
                with self.assertRaises(ValueError):
                    run_cli(["extract", "--no-csv"])

    def test_usage_errors_name_ledgerferry_not_main(self):
        argv0 = sys.argv[0]
        code, _out, err = run_cli(["extract", "--no-such-flag"])
        self.assertEqual(code, 2)
        self.assertIn("usage: ledgerferry extract", err)
        self.assertEqual(sys.argv[0], argv0)
        code, _out, err = run_cli(["count", "--no-such-flag"])
        self.assertEqual(code, 2)
        self.assertIn("usage: ledgerferry count", err)


class Cp1252Pipe(io.TextIOWrapper):
    """stdout/stderr as Windows hands them to a redirected program: a pipe or
    file in the ANSI code page (cp1252), not a console."""

    def __init__(self):
        super().__init__(io.BytesIO(), encoding="cp1252", errors="strict")

    def isatty(self):
        return False

    def text(self):
        self.flush()
        return self.buffer.getvalue().decode("utf-8")


class Cp1252Console(Cp1252Pipe):
    def isatty(self):
        return True


class RedirectedStdioTest(unittest.TestCase):
    """A path outside the code page (`\u0141\u00f3d\u017a`) printed to a
    redirected stdout. The frozen program ignores PYTHONIOENCODING, so
    without `configure_stdio` the print raises UnicodeEncodeError and the
    CSV export never runs."""

    NAME = "\u0141\u00f3d\u017a-test"
    ROOT = "Dvo\u0159\u00e1k root"

    def run_redirected(self, argv):
        out, err = Cp1252Pipe(), Cp1252Pipe()
        with mock.patch.object(sys, "stdout", out), \
                mock.patch.object(sys, "stderr", err):
            code = cli.main(argv)
        return code, out.text(), err.text()

    def test_csv_on_a_non_ascii_path_exits_zero_and_prints_it(self):
        base = tempfile.mkdtemp(prefix="lf-stdio-")
        self.addCleanup(shutil.rmtree, base, ignore_errors=True)
        root = os.path.join(base, self.NAME, self.ROOT)
        write_records(root, count=2)
        code, out, err = self.run_redirected(["csv", root])
        self.assertEqual(code, 0, err)
        self.assertIn(os.path.join(root, "csv"), out)
        self.assertTrue(os.path.isfile(os.path.join(root, "csv",
                                                    "summary.json")))

    def test_check_prints_a_non_ascii_detail(self):
        detail = "C:\\%s\\%s\\Example.QBW exists" % (self.NAME, self.ROOT)
        results = [checks.CheckResult(checks.OK, "Company file", detail)]
        with mock.patch.object(checks, "run_checks", return_value=results):
            code, out, err = self.run_redirected(["check"])
        self.assertEqual(code, 0, err)
        self.assertEqual(out.splitlines(), ["OK    Company file: %s" % detail])

    def test_a_console_keeps_its_encoding_and_other_streams_are_left_alone(self):
        console = Cp1252Console()
        cli.configure_stdio([console, io.StringIO(), None])
        self.assertEqual(console.encoding, "cp1252")
        self.assertEqual(console.errors, "backslashreplace")
        console.write(self.NAME)     # no UnicodeEncodeError
        pipe = Cp1252Pipe()
        cli.configure_stdio([pipe])
        self.assertEqual((pipe.encoding, pipe.errors, pipe.line_buffering),
                         ("utf-8", "backslashreplace", True))


class DispatchTest(unittest.TestCase):
    def test_no_arguments_opens_the_window(self):
        with mock.patch("ledgerferry.gui.main", return_value=0) as gui:
            self.assertEqual(run_cli([])[0], 0)
            self.assertEqual(run_cli(["gui"])[0], 0)
        self.assertEqual(gui.call_count, 2)

    def test_gui_takes_no_arguments(self):
        self.assertEqual(run_cli(["gui", "x"])[0], 2)

    def test_help_version_and_unknown(self):
        code, out, _err = run_cli(["help"])
        self.assertEqual(code, 0)
        for word in ("check", "count", "extract", "reports", "csv", "gui"):
            self.assertIn(word, out)
        code, out, _err = run_cli(["--version"])
        self.assertEqual((code, out), (0, "ledgerferry 0.1.0\n"))
        code, _out, err = run_cli(["nope"])
        self.assertEqual(code, 2)
        self.assertIn("unknown command 'nope'", err)

    def test_check_prints_one_line_per_result_and_exits_four_on_fail(self):
        results = [checks.CheckResult(checks.OK, "Windows", "fine"),
                   checks.CheckResult(checks.FAIL, "QuickBooks", "do this")]
        with mock.patch.object(checks, "run_checks",
                               return_value=results) as run:
            code, out, _err = run_cli(["check", "--company-file", "C:/a.QBW"])
        run.assert_called_once_with(
            "C:/a.QBW", output_folder=paths.default_extract_parent())
        self.assertEqual(code, 4)
        self.assertEqual(out.splitlines(), ["OK    Windows: fine",
                                            "FAIL  QuickBooks: do this"])

    def test_check_with_warnings_only_exits_zero(self):
        results = [checks.CheckResult(checks.WARN, "QuickBooks", "closed")]
        with mock.patch.object(checks, "run_checks", return_value=results):
            code, out, _err = run_cli(["check"])
        self.assertEqual((code, out), (0, "WARN  QuickBooks: closed\n"))

    def test_check_bad_argument_is_two(self):
        self.assertEqual(run_cli(["check", "--nope"])[0], 2)


class StopLineTest(unittest.TestCase):
    """The window's Stop: a `stop` line on the child's stdin. Real child
    processes (no QuickBooks), because what breaks is process-level: the
    exit code and the interpreter's shutdown."""

    CHILD = (
        "import sys, time\n"
        "from ledgerferry import cli\n"
        "cli.configure_stdio()\n"
        "cli.start_stop_watch()\n"
        "def run(argv):\n"
        "    try:\n"
        "        print('running', flush=True)\n"
        "        deadline = time.monotonic() + float(argv[0])\n"
        "        while time.monotonic() < deadline:\n"
        "            time.sleep(0.02)\n"
        "        return 3\n"
        "    finally:\n"
        "        print('cleanup', flush=True)\n"
        "sys.exit(cli.run_guarded(run, sys.argv[1:]))\n")

    def child(self, seconds):
        import subprocess
        env = dict(os.environ, PYTHONPATH=os.path.dirname(
            os.path.dirname(os.path.abspath(cli.__file__))))
        env[cli.STOP_ENV] = "1"
        return subprocess.Popen(
            [sys.executable, "-c", self.CHILD, str(seconds)],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT, env=env,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))

    def test_the_reader_leaves_the_exit_code_alone(self):
        """The break: the reader blocked in `sys.stdin`'s buffered reader
        at shutdown, which made every run end 0xC0000005 instead of its
        own code. The window keeps the pipe open until the child ends."""
        proc = self.child(0.3)
        try:
            # Not communicate(): it closes stdin, and the reader would end
            # at end of file before the shutdown.
            out = proc.stdout.read()
            proc.wait(timeout=60)
        finally:
            proc.kill()
            proc.stdin.close()
        self.assertEqual(proc.returncode, 3, out)
        self.assertIn(b"cleanup", out)

    def test_a_stop_line_stops_the_run_through_its_cleanup(self):
        proc = self.child(60)
        try:
            self.assertEqual(proc.stdout.readline().strip(), b"running")
            proc.stdin.write(b"stop\n")
            proc.stdin.flush()
            out, _err = proc.communicate(timeout=30)
        finally:
            proc.kill()
        self.assertEqual(proc.returncode, cli.STOPPED, out)
        self.assertIn(b"cleanup", out)
        self.assertIn(b"stopped on request", out)

    def test_no_reader_without_the_window_variable(self):
        self.assertIsNone(cli.start_stop_watch(environ={}))
        self.assertIsNone(cli.start_stop_watch(environ={cli.STOP_ENV: "0"}))


SAME = (0x2000, False)


def ready(**overrides):
    """The seams of a ready machine, with `overrides` replacing some."""
    seams = dict(
        platform="win32", bits=64, pywin32=True,
        registry=lambda view_64: "C:\\x\\QBXMLRP2.dll",
        file_exists=lambda path: True,
        service=lambda: 4,                                  # RUNNING
        probe=lambda: {"own": SAME, "quickbooks": [SAME], "enumerated": True},
        mismatch=extract.integrity_mismatch,
        company_problem=lambda path: None)
    seams.update(overrides)
    return seams


def statuses(results):
    return {result.name: result.status for result in results}


class ChecksTest(unittest.TestCase):
    def test_a_ready_machine_is_all_ok(self):
        results = checks.run_checks("C:/Data/sample.QBW", **ready())
        self.assertEqual(statuses(results), {
            "Windows": "OK", "64-bit": "OK", "pywin32": "OK",
            "QuickBooks SDK": "OK", "QuickBooks service": "OK",
            "QuickBooks": "OK", "Company file": "OK"})
        self.assertEqual(checks.exit_code(results), 0)

    def test_no_company_file_means_no_company_line(self):
        results = checks.run_checks(None, **ready())
        self.assertNotIn("Company file", statuses(results))

    def test_not_windows_stops_after_one_fail(self):
        results = checks.run_checks(None, **ready(platform="linux"))
        self.assertEqual([(r.status, r.name) for r in results],
                         [("FAIL", "Windows")])
        self.assertEqual(checks.exit_code(results), 4)

    def assert_fails(self, name, **overrides):
        results = checks.run_checks(None, **ready(**overrides))
        self.assertEqual(statuses(results)[name], "FAIL")
        self.assertEqual(checks.exit_code(results), 4)
        return [r for r in results if r.name == name][0].detail

    def test_32_bit_fails(self):
        self.assert_fails("64-bit", bits=32)

    def test_missing_pywin32_fails(self):
        self.assert_fails("pywin32", pywin32=False)

    def test_request_processor_not_registered_fails(self):
        detail = self.assert_fails("QuickBooks SDK",
                                   registry=lambda view_64: None)
        self.assertIn("not registered", detail)

    def test_request_processor_registered_32_bit_only_fails(self):
        detail = self.assert_fails(
            "QuickBooks SDK",
            registry=lambda view_64: None if view_64 else "C:\\x\\r.dll")
        self.assertIn("32-bit programs only", detail)

    def test_request_processor_file_missing_fails(self):
        detail = self.assert_fails("QuickBooks SDK",
                                   file_exists=lambda path: False)
        self.assertIn("file is missing", detail)

    def test_stopped_service_fails(self):
        detail = self.assert_fails("QuickBooks service", service=lambda: 1)
        self.assertIn(qbxml.QBCF_SERVICE, detail)

    def test_unreadable_service_is_a_warning(self):
        def unreadable():
            raise OSError("access denied")
        results = checks.run_checks(None, **ready(service=unreadable))
        self.assertEqual(statuses(results)["QuickBooks service"], "WARN")
        self.assertEqual(checks.exit_code(results), 0)

    def test_quickbooks_not_running_is_a_warning(self):
        results = checks.run_checks(None, **ready(probe=lambda: {
            "own": SAME, "quickbooks": [], "enumerated": True}))
        self.assertEqual(statuses(results)["QuickBooks"], "WARN")
        self.assertEqual(checks.exit_code(results), 0)

    def test_integrity_mismatch_fails(self):
        detail = self.assert_fails("QuickBooks", probe=lambda: {
            "own": SAME, "quickbooks": [(0x3000, True)], "enumerated": True})
        self.assertIn("0x3000", detail)

    def test_unreadable_process_list_fails(self):
        self.assert_fails("QuickBooks", probe=lambda: {
            "own": SAME, "quickbooks": [], "enumerated": False})

    def test_company_file_spelling_is_judged_before_the_filesystem(self):
        asked = []
        for path in ("\\\\host\\share\\sample.QBW", "//host/share/sample.QBW",
                     "\\\\?\\C:\\sample.QBW", "sample.QBW"):
            with self.subTest(path=path):
                results = checks.run_checks(path, **ready(
                    company_problem=lambda p: asked.append(p)))
                self.assertEqual(statuses(results)["Company file"], "FAIL")
                self.assertEqual(checks.exit_code(results), 4)
        self.assertEqual(asked, [])

    def test_company_file_must_be_a_qbw(self):
        for path in ("C:/Data/sample.QBB", "C:/Data/sample.qbm", "C:/Data/sample"):
            with self.subTest(path=path):
                results = checks.run_checks(path, **ready())
                self.assertEqual(statuses(results)["Company file"], "FAIL")
        results = checks.run_checks("C:/Data/sample.qbw", **ready())
        self.assertEqual(statuses(results)["Company file"], "OK")

    def test_missing_company_file_fails(self):
        results = checks.run_checks("C:/Data/sample.QBW", **ready(
            company_problem=lambda path: "missing"))
        self.assertEqual(statuses(results)["Company file"], "FAIL")

    def test_an_output_folder_in_onedrive_is_a_warning(self):
        env = {"OneDrive": "C:\\Users\\u\\OneDrive"}
        results = checks.run_checks(
            None, output_folder="C:\\Users\\u\\OneDrive\\LedgerFerry",
            environ=env, **ready())
        self.assertEqual(statuses(results)["Output folder"], "WARN")
        self.assertEqual(checks.exit_code(results), 0)   # a warning only
        detail = [r for r in results if r.name == "Output folder"][0].detail
        self.assertIn("uploaded to the cloud", detail)
        results = checks.run_checks(
            None, output_folder="C:\\Users\\u\\LedgerFerry", environ=env,
            **ready())
        self.assertEqual(statuses(results)["Output folder"], "OK")
        # No folder named, no line (the GUI and the CLI name one).
        self.assertNotIn("Output folder",
                         statuses(checks.run_checks(None, **ready())))

    def test_the_check_command_warns_about_a_default_parent_in_onedrive(self):
        home = os.path.join(tempfile.gettempdir(), "OneDrive - Example",
                            "lf-home")
        real = checks.run_checks
        with mock.patch.dict(os.environ, {"LEDGERFERRY_HOME": home}), \
                mock.patch.object(checks, "run_checks",
                                  lambda company, **kw: real(
                                      company, **dict(ready(), **kw))):
            code, out, _err = run_cli(["check"])
        self.assertEqual(code, 0)
        warn = [line for line in out.splitlines()
                if line.startswith("WARN") and "Output folder" in line]
        self.assertEqual(len(warn), 1, out)
        self.assertIn(os.path.join(home, "extracts"), warn[0])

    def test_line_format(self):
        self.assertEqual(
            checks.format_line(checks.CheckResult("OK", "Windows", "fine")),
            "OK    Windows: fine")
        self.assertEqual(
            checks.format_line(checks.CheckResult("WARN", "A", "b")),
            "WARN  A: b")

    @unittest.skipUnless(sys.platform == "win32", "Windows registry")
    def test_the_real_probes_never_create_the_request_processor(self):
        # The registry and the process list are read for real; creating the
        # COM object (which can start QuickBooks) must not happen.
        created = mock.Mock(side_effect=AssertionError("COM object created"))
        patches = [mock.patch.object(qbxml, "_create_processor", created)]
        try:
            import win32com.client
        except ImportError:
            pass
        else:
            patches.append(mock.patch.object(win32com.client, "Dispatch",
                                             created))
            patches.append(mock.patch.object(win32com.client, "DispatchEx",
                                             created))
        with contextlib.ExitStack() as stack:
            for patch in patches:
                stack.enter_context(patch)
            results = checks.run_checks(None, service=lambda: 4)
        created.assert_not_called()
        self.assertEqual(results[0].status, "OK")


if __name__ == "__main__":
    unittest.main()
