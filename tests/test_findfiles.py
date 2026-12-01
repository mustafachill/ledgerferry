"""Tests of the company-file search behind the window's "Find my company
files" button (`ledgerferry.findfiles`). Temporary folders only; no display,
no QuickBooks. Run from the repository root:

    py -3.12 -m unittest tests.test_findfiles

No file is ever created with a real company-file name: QuickBooks' file
monitor service reacts to every new `.QBW` on disk (see tests/test_spike.py).
The search takes the extension as an argument, so these tests look for the
harmless `.company` instead, and the real extension's rules (any case,
exactly that extension) are checked on bare strings.
"""

import os
import subprocess
import tempfile
import unittest

from ledgerferry import findfiles
from tests import test_spike  # noqa: F401  (installs the company-file guard)

EXT = ".company"


def find(roots, **kwargs):
    return findfiles.find_company_files(roots, extension=EXT, **kwargs)


def touch(path, mtime=None, size=1):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as handle:
        handle.write(b"x" * size)
    if mtime is not None:
        os.utime(path, (mtime, mtime))
    return path


def names(result):
    return [item.name for item in result.found]


def make_junction(link, target):
    """A directory junction (no admin needed); False when it cannot be
    made here."""
    try:
        done = subprocess.run(["cmd", "/c", "mklink", "/J", link, target],
                              capture_output=True, timeout=30)
    except (OSError, subprocess.SubprocessError):
        return False
    return done.returncode == 0 and os.path.isdir(link)


class IsCompanyFileTest(unittest.TestCase):
    def test_exactly_the_extension_in_any_case(self):
        for name in ("Example Co.QBW", "lower.qbw", "Mixed.QbW"):
            with self.subTest(name=name):
                self.assertTrue(findfiles.is_company_file(name))

    def test_other_extensions_and_a_bare_extension_are_not_company_files(self):
        for name in ("Example Co.QBW.TLG", "Example Co.QBW.ND", "backup.qbb",
                     "notes.txt", ".qbw", "qbw"):
            with self.subTest(name=name):
                self.assertFalse(findfiles.is_company_file(name))


class FindCompanyFilesTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.root = os.path.realpath(self._tmp.name)

    def p(self, *parts):
        return os.path.join(self.root, *parts)

    def test_finds_the_extension_in_any_case_recursively_and_only_that(self):
        touch(self.p("a", "Example Co.COMPANY"))
        touch(self.p("a", "b", "lower.company"))
        touch(self.p("Mixed.CoMpAnY"))
        touch(self.p("a", "Example Co.COMPANY.TLG"))
        touch(self.p("a", "Example Co.COMPANY.ND"))
        touch(self.p("a", "backup.other"))
        touch(self.p("a", ".company"))
        result = find([self.root])
        self.assertEqual(sorted(names(result)),
                         ["Example Co.COMPANY", "Mixed.CoMpAnY",
                          "lower.company"])
        self.assertIsNone(result.stopped)

    def test_each_hit_carries_folder_size_and_time_newest_first(self):
        touch(self.p("old", "old.company"), mtime=1_000_000_000, size=5)
        touch(self.p("new", "new.company"), mtime=1_700_000_000, size=7)
        result = find([self.root])
        self.assertEqual(names(result), ["new.company", "old.company"])
        first = result.found[0]
        self.assertEqual(first.folder, self.p("new"))
        self.assertEqual(first.size, 7)
        self.assertEqual(int(first.modified), 1_700_000_000)

    def test_skips_appdata_at_any_depth(self):
        touch(self.p("AppData", "Local", "in-appdata.company"))
        touch(self.p("user", "APPDATA", "also.company"))
        touch(self.p("user", "kept.company"))
        self.assertEqual(names(find([self.root])), ["kept.company"])

    def test_skips_a_hidden_folder_but_not_a_hidden_root(self):
        hidden = self.p("secret")
        touch(os.path.join(hidden, "hidden.company"))
        touch(self.p("shown", "shown.company"))
        done = subprocess.run(["attrib", "+h", hidden],
                              capture_output=True, timeout=30)
        if done.returncode != 0:
            self.skipTest("cannot set the hidden attribute here")
        self.assertEqual(names(find([self.root])), ["shown.company"])
        self.assertEqual(names(find([hidden])), ["hidden.company"])

    def test_does_not_follow_a_junction(self):
        outside = tempfile.TemporaryDirectory()
        self.addCleanup(outside.cleanup)
        touch(os.path.join(outside.name, "behind-junction.company"))
        touch(self.p("real", "real.company"))
        link = self.p("link")
        if not make_junction(link, outside.name):
            self.skipTest("cannot create a junction here")
        self.assertEqual(names(find([self.root])), ["real.company"])

    def test_does_not_follow_a_symlink(self):
        outside = tempfile.TemporaryDirectory()
        self.addCleanup(outside.cleanup)
        touch(os.path.join(outside.name, "behind-symlink.company"))
        touch(self.p("real", "real.company"))
        try:
            os.symlink(outside.name, self.p("sym"), target_is_directory=True)
        except (OSError, NotImplementedError):
            self.skipTest("cannot create a symlink without privileges")
        self.assertEqual(names(find([self.root])), ["real.company"])

    def test_skips_the_excluded_folder(self):
        touch(self.p("LedgerFerry", "2026", "extracted.company"))
        touch(self.p("Documents", "company.company"))
        result = find([self.root], exclude=[self.p("LedgerFerry")])
        self.assertEqual(names(result), ["company.company"])

    def test_cap_stops_the_search_and_says_so(self):
        for number in range(6):
            touch(self.p("f%d.company" % number))
        result = find([self.root], cap=4)
        self.assertEqual(len(result.found), 4)
        self.assertEqual(result.stopped, findfiles.STOPPED_CAP)

    def test_time_limit_stops_the_search_and_says_so(self):
        for number in range(10):
            touch(self.p("f%d.company" % number))
        ticks = iter(range(1000))
        # The deadline is read first, then once per root, folder and entry.
        # With a 3-second limit the second entry is past it.
        result = find([self.root], clock=lambda: next(ticks), time_limit=3)
        self.assertEqual(result.stopped, findfiles.STOPPED_TIME)
        self.assertLess(len(result.found), 10)
        self.assertGreaterEqual(len(result.found), 1)

    def test_a_large_root_does_not_use_the_time_of_the_next_one(self):
        """A remembered file at the top of a big drive must not starve the
        profile: each root gets its share of the time limit."""
        big, small = self.p("big"), self.p("small")
        for number in range(20):
            touch(os.path.join(big, "f%02d.company" % number))
        touch(os.path.join(small, "profile.company"))
        ticks = iter(range(1000))
        result = find([big, small], clock=lambda: next(ticks), time_limit=10)
        self.assertEqual(result.stopped, findfiles.STOPPED_TIME)
        self.assertIn("profile.company", names(result))
        self.assertLess(len(result.found), 21)

    def test_a_root_that_is_a_junction_is_not_entered(self):
        target = self.p("target")
        touch(os.path.join(target, "inside.company"))
        link = self.p("link")
        if not make_junction(link, target):
            self.skipTest("a junction cannot be made here")
        result = find([link])
        self.assertEqual(names(result), [])

    def test_an_unreadable_folder_is_skipped_silently(self):
        touch(self.p("locked", "locked.company"))
        touch(self.p("open", "open.company"))
        real = os.scandir

        def scandir(path):
            if os.path.basename(path) == "locked":
                raise PermissionError(5, "Access is denied")
            return real(path)

        result = find([self.root], scandir=scandir)
        self.assertEqual(names(result), ["open.company"])
        self.assertIsNone(result.stopped)

    def test_a_missing_root_is_skipped_and_a_file_seen_twice_listed_once(self):
        touch(self.p("a", "one.company"))
        result = find([self.p("missing"), self.root, self.p("a")])
        self.assertEqual(names(result), ["one.company"])


class SearchRootsTest(unittest.TestCase):
    def test_default_folder_remembered_folder_then_profile_local_only(self):
        env = {"PUBLIC": "C:\\Users\\Public", "USERPROFILE": "C:\\Users\\me"}
        roots = findfiles.search_roots(
            "D:\\books\\Co.company", environ=env, is_dir=lambda path: True,
            drive_type=lambda root: 3)
        self.assertEqual(roots, [
            "C:\\Users\\Public\\Documents\\Intuit\\QuickBooks",
            "D:\\books", "C:\\Users\\me"])

    def test_network_and_missing_folders_are_left_out(self):
        env = {"PUBLIC": "C:\\Users\\Public", "USERPROFILE": "C:\\Users\\me"}
        roots = findfiles.search_roots(
            "\\\\server\\share\\Co.company", environ=env,
            is_dir=lambda path: "Public" not in path,
            drive_type=lambda root: 3)
        self.assertEqual(roots, ["C:\\Users\\me"])
        roots = findfiles.search_roots(
            "Z:\\Co.company", environ=env, is_dir=lambda path: True,
            drive_type=lambda root: 4 if root.startswith("Z") else 3)
        self.assertNotIn("Z:\\", roots)
        self.assertEqual(len(roots), 2)


if __name__ == "__main__":
    unittest.main()
