r"""Test package. Run from the repository root, without installing:

    py -3.12 -m unittest discover -s tests -t .

Puts `src/` (the package) and `tools/` (the dev generators some tests cover)
on sys.path, and points `LEDGERFERRY_HOME` at a throwaway directory before
any ledgerferry module is imported, so no test reads or writes the real
`%LOCALAPPDATA%\LedgerFerry` or `%USERPROFILE%\LedgerFerry`.
"""

import atexit
import json
import os
import shutil
import sys
import tempfile

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_DIR = os.path.dirname(TESTS_DIR)
SRC_DIR = os.path.join(REPO_DIR, "src")
TOOLS_DIR = os.path.join(REPO_DIR, "tools")
FIXTURES_DIR = os.path.join(TESTS_DIR, "fixtures")

for _path in (TOOLS_DIR, SRC_DIR):
    if _path not in sys.path:
        sys.path.insert(0, _path)

HOME = tempfile.mkdtemp(prefix="ledgerferry-test-home-")
os.environ["LEDGERFERRY_HOME"] = HOME
atexit.register(shutil.rmtree, HOME, ignore_errors=True)

# The newest baseline `extract` finds on its own (a dry run's grid, a run
# without --spike): the synthetic spike result. Its year span fixes the grid
# several tests count on. `extract` uses a baseline
# only for the company file it was counted on, and takes a fresh one when an
# older version counted it, so the copy is stamped as counted by this version
# on the fake QuickBooks' own company file (`FakeProcessor`,
# `C:\fake\company.qbw`).
BASELINES = os.path.join(HOME, "baselines")
FAKE_COMPANY_FILE_NAME = "company.qbw"
os.makedirs(BASELINES)


def _stamp_baseline():
    from ledgerferry import __version__
    with open(os.path.join(FIXTURES_DIR, "spike-sample.json"),
              encoding="utf-8") as handle:
        result = json.load(handle)
    result["tool_version"] = __version__
    result["company_file"]["path"] = FAKE_COMPANY_FILE_NAME
    with open(os.path.join(BASELINES, "spike-20260105-0900.json"), "w",
              encoding="utf-8") as handle:
        json.dump(result, handle, indent=2)


_stamp_baseline()
