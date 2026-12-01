"""Tests of the manual-exports checklist (`ledgerferry.manualexports` and
`ledgerferry manual-exports ROOT`). Temporary folders only; no display, no
QuickBooks. Run from the repository root:

    py -3.12 -m unittest tests.test_manualexports

The risk boundaries only: the shipped data file loads and names exactly the
files the doc names, the verdict on each kind of file (good, bad, still being
written), the Lead condition read from a manifest, the state file's round
trip (and a corrupt one), and the command's exit codes.
"""

import contextlib
import io
import json
import os
import re
import tempfile
import time
import sys
import unittest
import zipfile
from unittest import mock

from ledgerferry import cli, manualexports as me
from tests import REPO_DIR
from tests import test_spike  # noqa: F401  (installs the company-file guard)

DOC = os.path.join(REPO_DIR, "docs", "manual-exports.md")
OLD = time.time() - 3600     # written an hour ago: stable at once


def write(path, data, mtime=OLD):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as handle:
        handle.write(data)
    if mtime is not None:
        os.utime(path, (mtime, mtime))
    return path


def xlsx_bytes(shared=None, workbook=True, sheet=None):
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        if workbook:
            archive.writestr("xl/workbook.xml", "<workbook/>")
        if shared is not None:
            archive.writestr("xl/sharedStrings.xml",
                             "<sst><si><t>%s</t></si></sst>" % shared)
        if sheet is not None:
            archive.writestr("xl/worksheets/sheet1.xml", sheet)
    return buffer.getvalue()


PNG = b"\x89PNG\r\n\x1a\n" + b"\x00" * 24
PDF = b"%PDF-1.7\n1 0 obj\n"


def items_by_id():
    return {item.id: item for item in me.load_items()}


def spec_of(item_id, index=0):
    return items_by_id()[item_id].files[index]


def finished_root(tmp, manifest=None):
    root = os.path.join(tmp, "20260115-093000")
    os.makedirs(root)
    data = {"finished_at": "2026-01-15T10:00:00"}
    data.update(manifest or {})
    with open(os.path.join(root, "manifest.json"), "w",
              encoding="utf-8") as handle:
        json.dump(data, handle)
    return root


LEAD_READ = {"types": {"Lead": {"slices": {"all": {"status": "done"}}}},
             "errors": []}
LEAD_REFUSED = {"types": {"Lead": {"slices": {"all": {"status": "error"}}}},
                "errors": [{"step": "Lead:all", "statusCode": 3231,
                            "message": "x", "class": "known_gap"}]}


class DataFileTest(unittest.TestCase):
    def test_nine_items_with_unique_ids_and_numbers_one_to_nine(self):
        items = me.load_items()
        self.assertEqual([item.number for item in items], list(range(1, 10)))
        self.assertEqual(len({item.id for item in items}), 9)
        for item in items:
            with self.subTest(item=item.id):
                self.assertTrue(item.steps)
                self.assertTrue(any(spec.min for spec in item.files))

    def test_every_file_name_in_the_data_is_in_the_doc(self):
        """The doc stays the canonical text: a name renamed in one place
        only fails here."""
        with open(DOC, encoding="utf-8") as handle:
            doc = handle.read()
        for item in me.load_items():
            for name in [spec.name for spec in item.files] + list(
                    item.also_named):
                with self.subTest(name=name):
                    self.assertIn("`%s`" % name, doc)

    def test_each_doc_name_matches_its_own_item_and_no_other(self):
        items = me.load_items()
        for item in items:
            for spec in item.files:
                # `07-cashflow-FY<year>.xlsx` -> `07-cashflow-FY2025.xlsx`
                example = re.sub(r"<[^>]+>", "2025", spec.name)
                with self.subTest(name=example):
                    self.assertTrue(me.matches(spec, example))
                    self.assertTrue(me.matches(spec, example.upper()))
                    others = [other.id for other in items
                              if other is not item
                              and any(me.matches(s, example)
                                      for s in other.files)]
                    self.assertEqual(others, [])

    def test_the_cash_flow_minimum_is_one_and_three_are_recommended(self):
        spec = spec_of("cash-flows")
        self.assertEqual((spec.min, spec.recommend), (1, 3))

    def test_the_lead_item_carries_the_condition_and_qbwin_is_optional(self):
        items = items_by_id()
        self.assertEqual(items["lead-center"].condition, "lead_refused")
        self.assertEqual(spec_of("verify-data", 1).min, 0)

    def test_a_malformed_data_file_raises_value_error(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "bad.json")
            for data in ({"items": []},
                         {"items": [{"id": "x", "title": "t", "why": "w",
                                     "where": "w", "steps": ["s"],
                                     "files": [{"name": "a.pdf",
                                                "pattern": "a",
                                                "extensions": [".pdf"],
                                                "min": 0}]}]}):
                with open(path, "w", encoding="utf-8") as handle:
                    json.dump(data, handle)
                with self.subTest(data=data), self.assertRaises(ValueError):
                    me.load_items(path)


class DetectionTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = self._tmp.name

    def tearDown(self):
        self._tmp.cleanup()

    def verdict(self, name, data, item_id, index=0):
        path = write(os.path.join(self.tmp, name), data)
        return me.check_file(path, spec_of(item_id, index))

    def test_a_good_audit_trail_workbook_is_ok(self):
        verdict = self.verdict("02-audit-trail.xlsx",
                               xlsx_bytes("Example Co Audit Trail"),
                               "audit-trail")
        self.assertEqual(verdict.state, me.OK)

    def test_the_title_word_is_found_in_any_case_and_in_a_sheet_header(self):
        self.assertEqual(self.verdict(
            "02-audit-trail.xlsx", xlsx_bytes("AUDIT TRAIL"),
            "audit-trail").state, me.OK)
        sheet = "<worksheet><headerFooter><oddHeader>&amp;CAudit Trail" \
                "</oddHeader></headerFooter></worksheet>"
        self.assertEqual(self.verdict(
            "02-audit-trail-b.xlsx", xlsx_bytes("Date", sheet=sheet),
            "audit-trail").state, me.OK)

    def test_a_workbook_of_another_report_is_check_the_file(self):
        verdict = self.verdict("02-audit-trail.xlsx",
                               xlsx_bytes("Profit & Loss"), "audit-trail")
        self.assertEqual(verdict.state, me.BAD)
        self.assertEqual(verdict.reason,
                         "this does not look like the Audit Trail report")

    def test_a_file_that_is_not_a_workbook_is_check_the_file(self):
        for data in (b"not a zip at all", xlsx_bytes("Audit Trail",
                                                     workbook=False)):
            with self.subTest(data=data[:8]):
                verdict = self.verdict("02-audit-trail.xlsx", data,
                                       "audit-trail")
                self.assertEqual(verdict.state, me.BAD)
                self.assertIn("not an Excel workbook", verdict.reason)

    def test_pdf_signature(self):
        self.assertEqual(self.verdict("09-memorized-reports.pdf", PDF,
                                      "memorized-reports").state, me.OK)
        bad = self.verdict("09-memorized-reports.pdf", PNG,
                           "memorized-reports")
        self.assertEqual((bad.state, bad.reason),
                         (me.BAD, "this is not a PDF file"))

    def test_png_signature(self):
        self.assertEqual(self.verdict("01-verify-data.png", PNG,
                                      "verify-data").state, me.OK)
        bad = self.verdict("01-verify-data.png", b"\xff\xd8\xff\xe0JFIF",
                           "verify-data")
        self.assertEqual((bad.state, bad.reason),
                         (me.BAD, "this is not a PNG image"))

    def test_text_files(self):
        good = ("Alice — Admin\n".encode("utf-8"),
                "Zoë - Sales\n".encode("cp1252"),
                "Ann - Admin\n".encode("utf-16"))
        for data in good:
            with self.subTest(data=data):
                self.assertEqual(self.verdict("06-users.txt", data,
                                              "users").state, me.OK)
        for data, reason in ((b"", "the file is empty"),
                             (b"  \r\n\t", "the file is empty"),
                             (b"PK\x03\x04\x00\x00binary",
                              "this does not look like a text file")):
            with self.subTest(data=data):
                verdict = self.verdict("06-users.txt", data, "users")
                self.assertEqual((verdict.state, verdict.reason),
                                 (me.BAD, reason))

    def test_a_long_utf8_text_cut_inside_a_character_is_still_text(self):
        """Only the first MAX_TEXT_BYTES are read; a character split by the
        cut must not turn a UTF-8 log into "not a text file" (the review's
        case: C3 81 is valid UTF-8 but 0x81 is undefined in cp1252)."""
        head = "Á log line\n".encode("utf-8")
        filler = b"x" * (me.MAX_TEXT_BYTES - len(head) - 1)
        data = head + filler + "é tail\n".encode("utf-8")
        self.assertEqual(len(head + filler) + 1, me.MAX_TEXT_BYTES)
        verdict = self.verdict("01-qbwin.log", data, "verify-data", 1)
        self.assertEqual(verdict.state, me.OK)

    def test_access_denied_is_its_own_plain_reason(self):
        path = write(os.path.join(self.tmp, "09-memorized-reports.pdf"), PDF)
        spec = spec_of("memorized-reports")
        denied = OSError(13, "Access is denied", path, 5)
        with mock.patch("builtins.open", side_effect=denied):
            verdict = me.check_file(path, spec)
        self.assertEqual(verdict.state, me.BAD)
        self.assertIn("not allowed to read this file", verdict.reason)

    def test_a_file_that_cannot_be_opened_is_busy_not_bad(self):
        """Locked by the program writing it: tried again next scan. (A
        directory cannot be opened as a file, as a locked file cannot.)"""
        path = os.path.join(self.tmp, "09-memorized-reports.pdf")
        os.makedirs(path)
        verdict = me.check_file(path, spec_of("memorized-reports"), size=10)
        self.assertEqual(verdict.state, me.BUSY)

    def test_a_file_being_written_is_judged_only_once_it_is_stable(self):
        folder = os.path.join(self.tmp, "manual-exports")
        name = "09-memorized-reports.pdf"
        now = time.time()
        write(os.path.join(folder, name), b"%PD", mtime=now)
        scanner = me.Scanner(me.load_items())
        self.assertEqual(scanner.scan(folder, now=now)[name].state, me.BUSY)
        # Still growing: still not judged.
        write(os.path.join(folder, name), PDF[:6], mtime=now + 1)
        self.assertEqual(scanner.scan(folder, now=now + 1)[name].state,
                         me.BUSY)
        # Finished, and unchanged between two scans: judged.
        write(os.path.join(folder, name), PDF, mtime=now + 2)
        self.assertEqual(scanner.scan(folder, now=now + 2)[name].state,
                         me.BUSY)
        self.assertEqual(scanner.scan(folder, now=now + 3)[name].state,
                         me.OK)

    def test_files_that_match_no_item_are_never_opened(self):
        folder = os.path.join(self.tmp, "manual-exports")
        write(os.path.join(folder, "notes.pdf"), b"garbage")
        write(os.path.join(folder, "checklist.json"), b"{}")
        self.assertEqual(me.Scanner(me.load_items()).scan(folder), {})


class ItemStatusTest(unittest.TestCase):
    def status(self, item_id, verdicts, **kwargs):
        return me.item_status(items_by_id()[item_id], verdicts, **kwargs)

    def test_nothing_there_is_to_do(self):
        status = self.status("audit-trail", {})
        self.assertEqual(status.status, me.TODO)
        self.assertIn("Waiting for a file named like 02-audit-trail.xlsx.",
                      status.details)

    def test_one_cash_flow_year_is_done_with_three_recommended(self):
        status = self.status("cash-flows", {
            "07-cashflow-FY2025.xlsx": me.Verdict(me.OK, "", 10)})
        self.assertEqual(status.status, me.DONE)
        self.assertIn("1 file found; 3 recommended.", status.details)

    def test_one_bad_half_of_a_split_audit_trail_is_check_the_file(self):
        status = self.status("audit-trail", {
            "02-audit-trail-a.xlsx": me.Verdict(me.OK, "", 10),
            "02-audit-trail-b.xlsx": me.Verdict(me.BAD, "the file is empty",
                                                0)})
        self.assertEqual(status.status, me.CHECK)

    def test_the_optional_qbwin_log_is_not_needed_for_done(self):
        status = self.status("verify-data", {
            "01-verify-data.png": me.Verdict(me.OK, "", 10)})
        self.assertEqual(status.status, me.DONE)

    def test_a_file_still_being_written_leaves_the_item_to_do(self):
        status = self.status("memorized-reports", {
            "09-memorized-reports.pdf": me.Verdict(me.BUSY, "busy", 3)})
        self.assertEqual(status.status, me.TODO)

    def test_a_mark_makes_it_not_needed(self):
        status = self.status("memorized-reports", {},
                             mark={"note": "empty list"})
        self.assertEqual((status.status, status.note, status.auto),
                         (me.NOT_NEEDED, "empty list", False))


class LeadConditionTest(unittest.TestCase):
    def lead_status(self, manifest):
        lead = items_by_id()["lead-center"]
        return me.statuses_from([lead], {}, me.empty_state(), manifest)[0]

    def test_lead_read_without_refusal_is_not_needed_automatically(self):
        status = self.lead_status(LEAD_READ)
        self.assertEqual((status.status, status.auto), (me.NOT_NEEDED, True))

    def test_lead_refused_is_to_do(self):
        self.assertTrue(me.lead_refused(LEAD_REFUSED))
        self.assertEqual(self.lead_status(LEAD_REFUSED).status, me.TODO)

    def test_an_error_entry_alone_counts_as_refused(self):
        manifest = {"types": {}, "errors": [
            {"step": "Lead", "statusCode": 3231}]}
        self.assertEqual(self.lead_status(manifest).status, me.TODO)

    def test_unknown_or_missing_manifest_is_to_do(self):
        for manifest in (None, {}, {"types": {"Customer": {}}},
                         {"types": {"Lead": {"slices": {}}}}, ["not", "a"]):
            with self.subTest(manifest=manifest):
                self.assertIsNone(me.lead_refused(manifest))
                self.assertEqual(self.lead_status(manifest).status, me.TODO)


class StateTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.root = finished_root(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_marks_round_trip_and_undo(self):
        state = me.mark_not_needed(me.empty_state(), "memorized-reports",
                                   "  the list is empty  ")
        me.save_state(self.root, state)
        loaded = me.load_state(self.root)
        self.assertEqual(loaded["marks"]["memorized-reports"]["note"],
                         "the list is empty")
        me.save_state(self.root, me.undo_mark(loaded, "memorized-reports"))
        self.assertEqual(me.load_state(self.root)["marks"], {})
        folder = me.folder_of(self.root)
        self.assertEqual(sorted(os.listdir(folder)), [me.STATE_FILE])

    def test_a_corrupt_state_file_gives_the_defaults(self):
        for text in ("{not json", "[1, 2]", '{"marks": "x"}', ""):
            write(me.state_path(self.root), text.encode("utf-8"))
            with self.subTest(text=text):
                self.assertEqual(me.load_state(self.root), me.empty_state())

    def test_a_malformed_mark_is_cleaned(self):
        write(me.state_path(self.root), json.dumps(
            {"marks": {"users": {"note": 5}, "x": "not a mark"}}).encode())
        self.assertEqual(me.load_state(self.root)["marks"],
                         {"users": {"note": "", "marked_at": ""}})

    def test_the_folder_is_never_made_where_the_root_is_missing(self):
        missing = os.path.join(self._tmp.name, "gone")
        with self.assertRaises(OSError):
            me.ensure_folder(missing)
        self.assertFalse(os.path.exists(missing))

    def test_the_folder_inherits_the_owner_only_acl(self):
        try:
            import win32security  # noqa: F401
        except ImportError:
            self.skipTest("pywin32 is not installed")
        from ledgerferry import extract
        # tests.test_extract swaps the ACL primitives for plain stand-ins at
        # import (for its own tests); this test needs the real one.
        test_extract = sys.modules.get("tests.test_extract")
        create = (test_extract._REAL_OWNER_ONLY_PRIMITIVES[0] if test_extract
                  else extract.create_owner_only_dir)
        root = os.path.join(self._tmp.name, "owner-only")
        create(root)
        folder = me.ensure_folder(root)
        self.assertIs(me.acl_inherited(folder), True)
        # The checker itself tells an ACL of its own apart: the root's is
        # protected (inheritance off), so it is not "inherited".
        self.assertIs(me.acl_inherited(root), False)


class CommandTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp = self._tmp.name

    def tearDown(self):
        self._tmp.cleanup()

    def run_cli(self, root):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = cli.main(["manual-exports", root])
        return code, out.getvalue(), err.getvalue()

    def test_a_folder_that_is_not_a_finished_extract_is_exit_5(self):
        unfinished = os.path.join(self.tmp, "unfinished")
        os.makedirs(unfinished)
        with open(os.path.join(unfinished, "manifest.json"), "w") as handle:
            json.dump({"types": {}}, handle)
        for root in (self.tmp, unfinished,
                     os.path.join(self.tmp, "missing")):
            with self.subTest(root=root):
                code, _out, err = self.run_cli(root)
                self.assertEqual(code, 5)
                self.assertTrue(err.startswith("ledgerferry: "))
        self.assertFalse(os.path.exists(os.path.join(unfinished, me.FOLDER)))

    def test_nothing_exported_yet_is_exit_1_and_creates_nothing(self):
        root = finished_root(self.tmp)
        code, out, _err = self.run_cli(root)
        self.assertEqual(code, 1)
        self.assertIn("2. Audit Trail report (Excel): To do", out)
        self.assertIn("Manual exports: 0 of 9 done.", out)
        self.assertFalse(os.path.exists(me.folder_of(root)))

    def test_everything_done_or_not_needed_is_exit_0(self):
        root = finished_root(self.tmp, LEAD_READ)
        folder = me.folder_of(root)
        secret = "Alice — Admin, hint: SECRET-VALUE"
        files = {
            "01-verify-data.png": PNG,
            "02-audit-trail.xlsx": xlsx_bytes("Audit Trail"),
            "04-template-invoice.pdf": PDF,
            "04-template-names.txt": b"Intuit Service Invoice\n",
            "06-users.txt": secret.encode("utf-8"),
            "07-cashflow-FY2025.xlsx": xlsx_bytes("Statement of Cash Flows"),
            "08-reconciliation-checking.xlsx": xlsx_bytes(
                "Reconciliation Summary"),
        }
        for name, data in files.items():
            write(os.path.join(folder, name), data)
        state = me.mark_not_needed(me.empty_state(), "memorized-transactions",
                                   "empty")
        state = me.mark_not_needed(state, "memorized-reports", "empty")
        me.save_state(root, state)
        code, out, _err = self.run_cli(root)
        self.assertEqual(code, 0, out)
        self.assertIn("Manual exports: 9 of 9 done.", out)
        self.assertIn("5. Lead Center: Not needed", out)
        # Names and verdicts only, never what a file holds.
        self.assertNotIn("SECRET-VALUE", out)

    def test_a_bad_file_is_exit_1_with_its_reason(self):
        root = finished_root(self.tmp)
        write(os.path.join(me.folder_of(root), "09-memorized-reports.pdf"),
              b"not a pdf")
        code, out, _err = self.run_cli(root)
        self.assertEqual(code, 1)
        self.assertIn("9. Memorized reports: Check the file — "
                      "09-memorized-reports.pdf: this is not a PDF file.", out)


if __name__ == "__main__":
    unittest.main()
