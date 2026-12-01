"""Tests of the window's pure logic: the command lines it runs, the child
command, and the banner each exit code shows. No display is needed and no
child process is started. Run from the repository root:

    py -3.12 -m unittest tests.test_gui_logic
"""

import datetime
import os
import tempfile
import types
import unittest
from unittest import mock

from ledgerferry import checks, gui


class BannerTest(unittest.TestCase):
    def test_every_documented_exit_code(self):
        csv_note = ("\nOpen the CSV files in Excel with Data \u2192 From "
                    "Text/CSV.")
        expected = {
            0: "Everything was extracted and verified." + csv_note,
            1: "Finished, but something did not match or could not be read "
               "\u2014 see the summary below and Details." + csv_note,
            2: "The run could not start or stopped early \u2014 see "
               "Details.",
            3: "Stopped by the read-only safety check \u2014 nothing was "
               "read.",
            4: "QuickBooks is not ready \u2014 run Check for details.",
            5: "That folder or company file cannot be used \u2014 see "
               "Details.",
        }
        for code, text in expected.items():
            with self.subTest(code=code):
                self.assertEqual(gui.banner_for(code, csv_written=True), text)

    def test_the_csv_note_only_after_a_run_that_wrote_csv_files(self):
        self.assertEqual(gui.banner_for(0),
                         "Everything was extracted and verified.")
        self.assertNotIn("Excel", gui.banner_for(1))
        self.assertIn("Excel", gui.banner_for(1, csv_written=True))
        self.assertNotIn("Excel", gui.banner_for(5, csv_written=True))
        self.assertNotIn("Excel", gui.banner_for(0, stopped=True,
                                                 csv_written=True))

    def test_the_csv_written_line(self):
        # What cli.export_csv prints after writing the files.
        self.assertTrue(gui.wrote_csv(
            "csv: 12 files, 3456 rows under C:\\x\\csv\r\n"))
        self.assertTrue(gui.wrote_csv("csv: 1 file, 0 rows under D:\\r"))
        for line in ("csv: skipped reports/x.json (not a readable report)",
                     "csv: removed stale csv/Old.csv",
                     "ledgerferry: the CSV export failed: x",
                     "[count] csv: 3 files, "):
            with self.subTest(line):
                self.assertFalse(gui.wrote_csv(line))

    def test_a_stopped_run_says_stopped_whatever_the_code(self):
        # TerminateProcess leaves exit code 1, which alone would read as
        # "something did not match".
        for code in (1, 0, -15, None):
            with self.subTest(code=code):
                banner = gui.banner_for(code, stopped=True)
                self.assertTrue(banner.startswith("Stopped."))
                self.assertIn("Resume", banner)

    def test_an_unknown_code_shows_no_exit_code(self):
        # The window's primary text never shows an exit code; the Details
        # log keeps it.
        self.assertEqual(gui.banner_for(9),
                         "The run ended unexpectedly — see Details.")

    def test_check_banner(self):
        def result(status):
            return checks.CheckResult(status, "x", "y")
        self.assertEqual(gui.check_banner([result("OK")]),
                         "Ready: every check passed.")
        self.assertEqual(gui.check_banner([result("OK"), result("WARN")]),
                         "Ready, with 1 note — see Details.")
        self.assertTrue(gui.check_banner(
            [result("WARN"), result("FAIL"), result("FAIL")])
            .startswith("2 checks failed"))


class CommandLineTest(unittest.TestCase):
    def test_start(self):
        self.assertEqual(
            gui.extract_args("C:\\Data\\sample.QBW", "D:\\out\\1"),
            ["extract", "--company-file", "C:\\Data\\sample.QBW",
             "--out", "D:\\out\\1"])
        self.assertEqual(
            gui.extract_args("C:\\Data\\sample.QBW", "D:\\out\\1",
                             auto_recover=False),
            ["extract", "--company-file", "C:\\Data\\sample.QBW",
             "--out", "D:\\out\\1", "--no-auto-recover"])

    def test_a_path_with_spaces_stays_one_argument(self):
        args = gui.extract_args("C:\\My Files\\Example Co.QBW",
                                "D:\\My Out")
        self.assertIn("C:\\My Files\\Example Co.QBW", args)
        self.assertIn("D:\\My Out", args)

    def test_resume(self):
        self.assertEqual(gui.resume_args("D:\\out\\1"),
                         ["extract", "--resume", "D:\\out\\1"])
        self.assertEqual(gui.resume_args("D:\\out\\1", auto_recover=False),
                         ["extract", "--resume", "D:\\out\\1",
                          "--no-auto-recover"])

    def test_child_from_source_runs_the_module(self):
        self.assertEqual(
            gui.child_command(["check"], frozen=False,
                              executable="C:\\Py\\python.exe"),
            ["C:\\Py\\python.exe", "-P", "-m", "ledgerferry", "check"])

    def test_the_child_runs_in_the_home_folder(self):
        with tempfile.TemporaryDirectory() as home:
            self.assertEqual(gui.child_cwd(home), home)
            self.assertIsNone(gui.child_cwd(os.path.join(home, "missing")))
        self.assertTrue(os.path.isdir(gui.child_cwd()))

    def test_an_output_folder_in_onedrive_shows_the_warning(self):
        env = {"OneDrive": "C:\\Users\\u\\OneDrive"}
        note = gui.output_warning("C:\\Users\\u\\OneDrive\\LF\\1", env)
        self.assertIn("uploaded to the cloud", note)
        self.assertIn("uploaded to the cloud", gui.output_warning(
            "D:\\OneDrive - Contoso\\LF", {}))
        self.assertEqual(gui.output_warning("C:\\Users\\u\\LedgerFerry\\1",
                                            env), "")
        self.assertEqual(gui.output_warning("  ", env), "")

    def test_child_when_frozen_is_the_sibling_console_exe(self):
        self.assertEqual(
            gui.child_command(["extract", "--resume", "D:\\r"], frozen=True,
                              executable="C:\\App\\LedgerFerry.exe"),
            [os.path.join("C:\\App", "ledgerferry-cli.exe"),
             "extract", "--resume", "D:\\r"])

    def test_child_env_is_unbuffered_utf8_and_keeps_the_rest(self):
        env = gui.child_env({"LEDGERFERRY_HOME": "D:\\h",
                             "PYTHONUNBUFFERED": "0"})
        self.assertEqual(env, {"LEDGERFERRY_HOME": "D:\\h",
                               "PYTHONUNBUFFERED": "1",
                               "PYTHONIOENCODING": "utf-8",
                               "LEDGERFERRY_STOP_ON_STDIN": "1"})

    def test_only_a_changed_text_leaves_the_default_output(self):
        """Tab or Ctrl+C in the field changes nothing, so the next Start
        still stamps a new folder; a typed or browsed folder is the
        user's. The break: the old `<Key>` binding flagged any key."""
        stamped = "C:\\Users\\u\\LedgerFerry\\20260304-050607"
        self.assertTrue(gui.is_default_output(stamped, stamped))
        self.assertTrue(gui.is_default_output("  " + stamped.lower() + " ",
                                              stamped))
        self.assertFalse(gui.is_default_output(stamped + "-mine", stamped))
        self.assertFalse(gui.is_default_output("D:\\out", stamped))

    def test_start_problem(self):
        self.assertIsNotNone(gui.start_problem("", "D:\\out"))
        self.assertIsNotNone(gui.start_problem("  ", "D:\\out"))
        self.assertIsNotNone(gui.start_problem("C:\\a.QBW", ""))
        self.assertIsNone(gui.start_problem("C:\\a.QBW", "D:\\out"))

    def test_default_output_folder_is_a_stamp_under_the_parent(self):
        now = datetime.datetime(2026, 3, 4, 5, 6, 7)   # local, naive
        self.assertEqual(gui.default_output_folder("D:\\LF", now),
                         os.path.join("D:\\LF", "20260304-050607"))


class ConnectionFailureTest(unittest.TestCase):
    def test_exit_6_has_its_own_banner_not_finished(self):
        """The break: exit 6 falling back to the exit-1 "Finished, but..."
        banner (no manifest exists) or to the unknown-code text."""
        banner = gui.banner_for(6)
        self.assertTrue(banner.startswith("Could not connect to QuickBooks"))
        self.assertIn("nothing was read", banner)
        self.assertNotIn("Finished", banner)
        self.assertNotIn("manifest", banner)
        # Even a CSV line seen on the way does not add the Excel note.
        self.assertEqual(gui.banner_for(6, csv_written=True), banner)
        self.assertEqual(gui.outcome_banner(6, None), banner)

    def test_the_first_run_question_is_asked_only_when_needed(self):
        self.assertTrue(gui.needs_first_run_prompt(False, False))
        self.assertFalse(gui.needs_first_run_prompt(True, False))
        self.assertFalse(gui.needs_first_run_prompt(False, True))
        self.assertFalse(gui.needs_first_run_prompt(False, None))

    def test_quickbooks_running_reads_the_probe(self):
        self.assertTrue(gui.quickbooks_running(
            lambda: {"quickbooks": [(0x2000, False)], "enumerated": True}))
        self.assertFalse(gui.quickbooks_running(
            lambda: {"quickbooks": [], "enumerated": True}))
        self.assertIsNone(gui.quickbooks_running(
            lambda: {"quickbooks": [], "enumerated": False}))

        def broken():
            raise OSError("no process list")
        self.assertIsNone(gui.quickbooks_running(broken))

    def test_a_rebuilt_exe_is_a_new_program(self):
        """QuickBooks binds its permission to the exe file, so a frozen
        program's identity includes size and time; from source it is the
        interpreter's path."""
        def stat(size, mtime):
            return lambda _path: types.SimpleNamespace(st_size=size,
                                                       st_mtime=mtime)
        exe = "C:\\App\\LedgerFerry.exe"
        old = gui.program_identity(exe, True, stat(100, 1000))
        self.assertIn("ledgerferry-cli.exe", old)
        self.assertNotEqual(old, gui.program_identity(exe, True,
                                                      stat(101, 1000)))
        self.assertNotEqual(old, gui.program_identity(exe, True,
                                                      stat(100, 2000)))
        self.assertEqual(gui.program_identity("C:\\Py\\python.exe", False),
                         os.path.normcase("C:\\Py\\python.exe"))
        a = gui.connection_key(old, "C:\\Data\\a.QBW")
        self.assertEqual(a, gui.connection_key(old, "c:\\data\\A.qbw "))
        self.assertNotEqual(a, gui.connection_key(old, "C:\\Data\\b.QBW"))
        self.assertNotIn("Data", a)


class OutcomeTest(unittest.TestCase):
    def manifest(self, mismatched=(), restrictions=(), total=76):
        return {"records_total": 9696, "types": {"Customer": {"records": 9}},
                "reconcile": {"matched": total - len(mismatched),
                              "total": total, "mismatched": list(mismatched),
                              "excused": ["Lead"],
                              "restrictions": list(restrictions)},
                "error_classes": {"unexpected": 2}}

    AUDIT_TRAIL = {"columns_unmeasured", "report_empty_where_records_exist",
                   "report_filter_subtitle_unreadable",
                   "report_slices_errored"}

    def judged(self, manifest, csv_written=True, reasons=None,
               crosscheck=(), types=("AuditTrail",)):
        """outcome_banner(1, ...) with extract's recomputing verdicts set to
        what a manifest would give: the sample's (the Audit Trail reasons
        only) unless a case says otherwise."""
        reasons = self.AUDIT_TRAIL if reasons is None else reasons
        with mock.patch("ledgerferry.extract.unverified_claims",
                        return_value=sorted(reasons)), \
                mock.patch("ledgerferry.extract.crosscheck_failures",
                           return_value=list(crosscheck)), \
                mock.patch.object(gui, "_note_types",
                                  return_value=set(types)):
            return gui.outcome_banner(1, manifest, csv_written=csv_written)

    def sample(self, **changes):
        manifest = self.manifest()
        manifest["errors"] = [
            {"step": "report:AuditTrail", "class": "unexpected"},
            {"step": "Customer", "class": "known_gap"}]
        manifest.update(changes)
        return manifest

    def test_only_the_measured_audit_trail_notes_finish_with_notes(self):
        """The break: any other exit-1 reason (a transaction the Journal
        names and no query returned, an error outside the Audit Trail, a
        count mismatch, no CSV) read as "finished with notes"."""
        banner = self.judged(self.sample())
        self.assertTrue(banner.startswith("Finished with notes"))
        self.assertIn("Audit Trail", banner)
        self.assertNotIn("sample", banner)
        self.assertNotIn("every record was copied", banner)
        other_error = self.sample(errors=[
            {"step": "report:AuditTrail", "class": "unexpected"},
            {"step": "Invoice", "class": "unexpected"}])
        cases = {
            "journal cross-check": dict(crosscheck=["journal_txn_not_extracted"]),
            "other reason": dict(reasons=self.AUDIT_TRAIL
                                 | {"nothing_reconciled"}),
            "no note at all": dict(reasons=set()),
            "other report type": dict(types=("AuditTrail", "GeneralLedger")),
            "no csv": dict(csv_written=False),
        }
        for name, kwargs in cases.items():
            with self.subTest(name):
                self.assertEqual(self.judged(self.sample(), **kwargs),
                                 gui.BANNERS[1] + ("\n" + gui.CSV_NOTE
                                                   if kwargs.get(
                                                       "csv_written", True)
                                                   else ""))
        for name, manifest in (
                ("error outside the Audit Trail", other_error),
                ("mismatch", self.manifest(mismatched=["Invoice"])),
                ("narrowed", self.manifest(restrictions=["--only"])),
                ("nothing compared", self.manifest(total=0)),
                ("no manifest", None)):
            with self.subTest(name):
                self.assertTrue(self.judged(manifest).startswith(
                    gui.BANNERS[1]))
        self.assertEqual(gui.outcome_banner(1, self.sample(), stopped=True),
                         gui.STOPPED_BANNER)

    def test_the_summary_says_it_in_plain_words(self):
        lines = gui.run_summary(self.manifest(mismatched=["Invoice"]),
                                "D:\\out\\1", "D:\\out\\1\\csv",
                                ["Errors while reading: 2."])
        self.assertEqual(lines, [
            "Records copied: 9,696 in 1 record type.",
            "Matched QuickBooks' own count: 75 of 76 record types "
            "(1 could not be compared).",
            "Did not match: Invoice.",
            "Needs a look (see Details):",
            "\u2022 Errors while reading: 2.",
            "Saved in: D:\\out\\1",
            "Spreadsheets (CSV): D:\\out\\1\\csv"])
        self.assertEqual(gui.run_summary(None, "D:\\x"), ["Saved in: D:\\x"])

    def test_needs_a_look_names_what_went_wrong(self):
        with mock.patch("ledgerferry.extract.unverified_claims",
                        return_value=["nothing_reconciled"]), \
                mock.patch("ledgerferry.extract.crosscheck_failures",
                           return_value=["journal_txn_not_extracted"]):
            lines = gui.needs_a_look(self.manifest(mismatched=["Invoice"]),
                                     csv_written=False)
        self.assertEqual(lines, [
            "The spreadsheets (CSV files) were not written.",
            "Record counts that do not match QuickBooks' own count: Invoice.",
            "QuickBooks' own ledger (Journal or trial balance) does not "
            "agree with what was copied.",
            "The record counts could not be compared with QuickBooks' own "
            "count.",
            "Errors while reading: 2."])

    def test_a_stop_that_arrived_after_the_run_finished(self):
        finished = {"finished_at": "2026-11-30T12:00:00Z"}
        self.assertEqual(gui.settle_stop(2, False, None), (2, False))
        self.assertEqual(gui.settle_stop(1, True, None), (1, False))
        self.assertEqual(gui.settle_stop(2, True, {"finished_at": None}),
                         (2, True))
        with mock.patch("ledgerferry.extract.exit_code", return_value=0):
            self.assertEqual(gui.settle_stop(3221225786, True, finished,
                                             csv_written=True), (0, False))
            self.assertEqual(gui.settle_stop(2, True, finished), (1, False))
        self.assertEqual(gui.banner_for(2, stopped=True, resumable=False),
                         "Stopped before anything was copied.")

    def test_readable_type_names(self):
        self.assertEqual(gui.readable_type("ItemInventoryAssembly"),
                         "Item Inventory Assembly")
        self.assertEqual(gui.readable_type("AuditTrail"), "Audit Trail")
        self.assertEqual(gui.readable_type("1099Detail"), "1099 Detail")
        self.assertEqual(gui.readable_type("PayrollYTDDetail"),
                         "Payroll YTD Detail")


class FreshFolderTest(unittest.TestCase):
    """The folder Start writes into. The break: Start after a run (or a
    Resume) reusing that run's folder, which the CLI refuses (exit 5), or
    a non-empty folder of the user's being used without asking."""

    stamped = os.path.join("C:\\Users\\u\\LedgerFerry", "20260304-050607")

    def test_the_window_stamp_or_an_empty_field_gets_a_fresh_folder(self):
        for value in (self.stamped, "", "   "):
            with self.subTest(value=value):
                self.assertEqual(
                    gui.plan_output(value, self.stamped, (),
                                    listdir=lambda _p: ["x"]),
                    ("fresh", "C:\\Users\\u\\LedgerFerry"))

    def test_a_folder_a_run_already_wrote_into_gets_a_fresh_folder(self):
        """A custom folder after its run, and a resumed folder that holds
        files: never the same folder again."""
        used = ["D:/Exports/Q4", "C:/Users/u/LedgerFerry/20250101-000000"]
        full = dict(listdir=lambda _p: ["json"], root_state=lambda _p: "root")
        self.assertEqual(
            gui.plan_output("D:/Exports/Q4 ", self.stamped, used, **full),
            ("fresh", os.path.abspath("D:/Exports")))
        self.assertEqual(gui.plan_output("d:/exports/q4", self.stamped,
                                         used, **full)[0], "fresh")
        self.assertEqual(
            gui.plan_output(used[1], self.stamped, used, **full),
            ("fresh", os.path.abspath("C:/Users/u/LedgerFerry")))

    def test_a_used_folder_that_stayed_empty_is_still_the_users(self):
        """A run refused before it created anything (exit 6, 4, 5) leaves
        the chosen folder empty: the next Start uses it, not a stamp under
        its parent."""
        def missing(_path):
            raise FileNotFoundError(_path)
        for listdir in (missing, lambda _p: []):
            with self.subTest(listdir=listdir):
                self.assertEqual(
                    gui.plan_output("D:/Exports/Acme", self.stamped,
                                    ["D:/Exports/Acme"], listdir=listdir),
                    ("use", os.path.abspath("D:/Exports/Acme")))

    def test_an_unfinished_extract_is_offered_for_resume(self):
        """Never a new run inside a stopped one, used before or not."""
        for used in ((), ["D:/Runs/1"]):
            with self.subTest(used=used):
                self.assertEqual(
                    gui.plan_output("D:/Runs/1", self.stamped, used,
                                    listdir=lambda _p: ["checkpoint.json"],
                                    root_state=lambda _p: "resumable"),
                    ("resume", os.path.abspath("D:/Runs/1")))

    def test_a_finished_extract_is_refused(self):
        self.assertEqual(
            gui.plan_output("D:/Runs/2", self.stamped, (),
                            listdir=lambda _p: ["manifest.json"],
                            root_state=lambda _p: "root"),
            ("root", os.path.abspath("D:/Runs/2")))

    def test_a_chosen_folder_is_used_only_when_new_or_empty(self):
        def missing(_path):
            raise FileNotFoundError(_path)
        self.assertEqual(gui.plan_output("D:/New", self.stamped, (),
                                         listdir=missing),
                         ("use", os.path.abspath("D:/New")))
        self.assertEqual(gui.plan_output("D:/Empty", self.stamped, (),
                                         listdir=lambda _p: []),
                         ("use", os.path.abspath("D:/Empty")))
        self.assertEqual(gui.plan_output("D:/Full", self.stamped, (),
                                         listdir=lambda _p: ["a.txt"],
                                         root_state=lambda _p: None),
                         ("not-empty", os.path.abspath("D:/Full")))

    def test_the_root_state_of_real_folders(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = os.path.join(tmp, "mine")
            self.assertEqual(gui.plan_output(folder, self.stamped)[0], "use")
            os.makedirs(os.path.join(folder, "json"))
            self.assertEqual(gui.extract_root_state(folder), "root")
            self.assertEqual(gui.plan_output(folder, self.stamped)[0],
                             "root")
            self.assertEqual(gui.plan_output(folder, self.stamped, [folder]),
                             ("fresh", tmp))
            with open(os.path.join(folder, "checkpoint.json"), "w") as handle:
                handle.write("{}")
            self.assertEqual(gui.extract_root_state(folder), "resumable")
            self.assertEqual(gui.plan_output(folder, self.stamped, [folder]),
                             ("resume", folder))
            with open(os.path.join(folder, "manifest.json"), "w") as handle:
                handle.write('{"finished_at": "2026-11-30T12:00:00Z"}')
            self.assertEqual(gui.extract_root_state(folder), "root")
            self.assertFalse(gui.is_resumable(folder))
            other = os.path.join(tmp, "other")
            os.makedirs(other)
            with open(os.path.join(other, "notes.txt"), "w") as handle:
                handle.write("x")
            self.assertIsNone(gui.extract_root_state(other))
            self.assertTrue(gui.has_content(other))
            self.assertFalse(gui.has_content(os.path.join(tmp, "none")))


class SettingsTest(unittest.TestCase):
    def test_missing_or_corrupt_settings_give_the_defaults(self):
        defaults = {"company_file": "", "output_parent": "",
                    "help_shown": False, "connected": []}
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "window-settings.json")
            self.assertEqual(gui.load_settings(path), defaults)
            self.assertEqual(gui.load_settings(None), defaults)
            for content in (b"{not json", b"\xff\xfe\x00garbage", b"[1, 2]",
                            b"null", b""):
                with self.subTest(content=content):
                    with open(path, "wb") as handle:
                        handle.write(content)
                    self.assertEqual(gui.load_settings(path), defaults)
            with open(path, "w", encoding="utf-8") as handle:
                handle.write('{"company_file": 5, "help_shown": "yes", '
                             '"connected": ["ab", 3], "output_parent": "D:\\\\x"}')
            self.assertEqual(gui.load_settings(path), {
                "company_file": "", "output_parent": "D:\\x",
                "help_shown": False, "connected": ["ab"]})

    def test_settings_round_trip(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "sub", "window-settings.json")
            settings = {"company_file": "C:\\a.QBW", "output_parent": "D:\\o",
                        "help_shown": True, "connected": ["k"]}
            self.assertTrue(gui.save_settings(path, settings))
            self.assertEqual(gui.load_settings(path), settings)
            self.assertEqual(os.listdir(os.path.dirname(path)),
                             ["window-settings.json"])


class StepTest(unittest.TestCase):
    """The step line from the child's real progress lines (the shapes of
    a full run: the count, the record phase, the reports, the verdict)."""

    RUN = [
        ("app: LedgerFerry", None),
        ("baseline: counting the company file first (metadata only, "
         "read-only)", 1),
        ("[host]", 1), ("[company]", 1),
        ("[count] Customer: 146 (iterator, 0.125s)", 1),
        ("[attachments]", 1), ("0 directories", 1),
        ("baseline: counted 76 types in 22.3 s", 1),
        ("plan: 364 report requests over 26 report types", 1),
        ("[host]", 2), ("[qbxml] 18.0", 2), ("[company]", 2),
        ("[Customer] all: 146 records, 0.4s", 2),
        ("!! CRASHED: QuickBooks is showing its Unrecoverable Error dialog "
         "(Invoice in flight); clicked Don't Send automatically", 2),
        ("[reports]", 3),
        ("[AuditTrail] m202401: 9 rows, 1.2s", 3),
        ("[Customer] all: 1 records, 0.1s", 3),     # never back to 2
        ("[attachments]", 3),
        ("[attachments] copy: 0 files, 0.0s", 3),
        ("reconcile: 72/76 match, 0 MISMATCH, 4 excused", 4),
        ("journal: 60 slices read", 4),
        ("manifest: C:\\x\\manifest.json (17 error entries)", 4),
        ("csv: 932 files, 51057 rows under C:\\x\\csv", 4),
    ]

    def test_a_full_run_walks_the_four_steps(self):
        progress = gui.RunProgress()
        seen = []
        for line, step in self.RUN:
            progress.feed(line + "\n")
            seen.append(progress.step)
            with self.subTest(line=line):
                self.assertEqual(progress.step, step)
        self.assertEqual(progress.crashes, 1)
        self.assertTrue(progress.connected)
        self.assertEqual(gui.step_text(2), "Step 2 of 4: Reading records")
        self.assertEqual(gui.step_text(None),
                         "Starting \u2014 connecting to QuickBooks\u2026")

    def test_a_box_left_on_screen_is_noticed(self):
        """`extract.LEFTOVER_BOX_LINE` (a terminate box still on screen)
        sets the flag the end summary turns into a plain sentence."""
        from ledgerferry import extract
        progress = gui.RunProgress()
        progress.feed("!! CRASHED earlier: Windows' terminate box for "
                      "QBW.EXE was still on screen at the end of the run; "
                      "clicked its one button (OK) and it closed")
        self.assertFalse(progress.leftover_box)
        self.assertEqual(progress.crashes, 0)
        progress.feed(extract.LEFTOVER_BOX_LINE + "\n")
        self.assertTrue(progress.leftover_box)
        self.assertEqual(progress.crashes, 0)
        self.assertIn("Click OK on it", gui.LEFTOVER_BOX_TEXT)

    def test_only_a_box_still_on_screen_is_noticed(self):
        """The lines of boxes that closed (the end-of-run count, an earlier
        crash's box answered in the run) are not a box left on screen; the
        plain line printed after a count is."""
        from ledgerferry import extract
        import io
        stream = io.StringIO()
        printer = extract.Printer(stream)
        printer.crash_recovery("acknowledged_earlier")
        printer.crash_recovery("acknowledged_queued")
        printer.crash_recovery("ack_unverified")
        printer.crash_recovery("leftover_acknowledged", count=3)
        progress = gui.RunProgress()
        for line in stream.getvalue().splitlines():
            progress.feed(line)
        self.assertFalse(progress.leftover_box)
        self.assertEqual(progress.crashes, 0)
        progress.feed(extract.LEFTOVER_BOX_LINE)
        self.assertTrue(progress.leftover_box)

    def test_a_run_without_a_count_starts_at_reading(self):
        progress = gui.RunProgress()
        for line in ("baseline: using spike-1.json (counted x)", "[host]"):
            progress.feed(line)
        self.assertEqual(progress.step, 2)

    def test_nothing_mapped_means_not_connected(self):
        progress = gui.RunProgress()
        for line in ("app: LedgerFerry",
                     "error: could not talk to QuickBooks: x", "hint: y"):
            progress.feed(line)
        self.assertIsNone(progress.step)
        self.assertFalse(progress.connected)

    def test_the_run_estimate(self):
        progress = gui.RunProgress()
        progress.feed("plan: rough estimate 39 min for the reports (22 min "
                      "at default per-request and per-row rates)")
        self.assertEqual(progress.estimate_minutes, 39)
        progress.feed("plan: rough estimate ~1 min for the 2257 records the "
                      "baseline counted (~0.039 s a record), ~0.7 h in all; "
                      "the real time depends on the company file")
        self.assertAlmostEqual(progress.estimate_minutes, 42)
        self.assertIn("about 42 min", progress.detail_text(5))
        self.assertEqual(gui.estimate_text(150), "about 2.5 hours")
        self.assertEqual(gui.format_elapsed(65), "1:05")
        self.assertEqual(gui.format_elapsed(3909), "1:05:09")


class WindowLogTest(unittest.TestCase):
    def test_the_log_goes_only_into_a_folder_a_run_made(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.assertIsNone(gui.save_window_log(tmp, "line\n"))
            self.assertEqual(os.listdir(tmp), [])
            with open(os.path.join(tmp, "checkpoint.json"), "w") as handle:
                handle.write("{}")
            path = gui.save_window_log(tmp, "line\n")
            self.assertEqual(path, os.path.join(tmp, "ledgerferry-window.log"))
            with open(path, encoding="utf-8") as handle:
                self.assertIn("line", handle.read())
            self.assertTrue(gui.is_resumable(tmp))
        self.assertFalse(gui.is_resumable(None))


class FakeChild:
    def __init__(self, code=None):
        self.code = code
        self.terminated = False

    def poll(self):
        return self.code

    def terminate(self):
        self.terminated = True


class StopTest(unittest.TestCase):
    """`App.stop` on a stand-in for the window (no display): the decision
    whether a run is stopped."""

    def app(self, child):
        lines = []
        return types.SimpleNamespace(child=child, root=None, stopped=False,
                                     last_folder=None,
                                     append=lines.append, lines=lines)

    def stop(self, app, answer):
        with mock.patch("tkinter.messagebox.askyesno",
                        side_effect=answer) as ask:
            gui.App.stop(app)
        return ask

    def test_child_running(self):
        self.assertFalse(gui.child_running(None))
        self.assertFalse(gui.child_running(FakeChild(0)))
        self.assertFalse(gui.child_running(FakeChild(1)))
        self.assertTrue(gui.child_running(FakeChild(None)))

    def test_confirmed_stop_of_a_running_child(self):
        child = FakeChild()
        app = self.app(child)
        self.stop(app, lambda *a, **k: True)
        self.assertTrue(app.stopped)
        self.assertTrue(child.terminated)

    def test_declined_stop_changes_nothing(self):
        child = FakeChild()
        app = self.app(child)
        self.stop(app, lambda *a, **k: False)
        self.assertFalse(app.stopped)
        self.assertFalse(child.terminated)
        self.assertEqual(app.lines, [])

    def test_a_child_that_ended_during_the_dialog_is_not_stopped(self):
        child = FakeChild()
        app = self.app(child)

        def answer(*_args, **_kwargs):
            child.code = 0          # it finished while the dialog was open
            return True
        self.stop(app, answer)
        self.assertFalse(app.stopped)
        self.assertFalse(child.terminated)
        self.assertEqual(app.lines, [])

    def test_a_child_cleared_by_the_poll_during_the_dialog(self):
        app = self.app(FakeChild())

        def answer(*_args, **_kwargs):
            app.child = None        # poll() saw the exit and cleared it
            return True
        self.stop(app, answer)
        self.assertFalse(app.stopped)
        self.assertEqual(app.lines, [])

    def test_no_dialog_when_nothing_runs(self):
        ask = self.stop(self.app(FakeChild(0)), lambda *a, **k: True)
        ask.assert_not_called()


class FoundRowTest(unittest.TestCase):
    def test_a_modified_time_windows_cannot_show_reads_unknown(self):
        from ledgerferry import findfiles
        for modified in (-1e12, 1e20):
            item = findfiles.Found("C:/x/a.company", "a.company", "C:/x",
                                   modified, 2048)
            with self.subTest(modified=modified):
                self.assertEqual(gui.found_row(item),
                                 ("a.company", "C:/x", "unknown", "2 KB"))


if __name__ == "__main__":
    unittest.main()
