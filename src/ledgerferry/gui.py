"""The LedgerFerry window (tkinter, standard library only).

The window does no extraction of its own. Start and Resume run the same
command line a terminal would (`ledgerferry extract ...`) in a child
process, so COM and the long run stay out of the window's process and the
window stays responsive; the child's output streams into the Details log
and drives the step line, and its exit code plus the manifest it wrote
become the result. Check runs the environment check (`checks.py`) in this
process, on a worker thread, because it opens no company file and sends
nothing to QuickBooks.

Threads never touch tk: the reader threads put lines on a queue and the
window drains it with `after()` polling.

The pure parts -- the command lines, the child command, the banner text, the
step a progress line belongs to, the folder a Start uses, the summary read
from a manifest, the remembered settings -- are module functions, tested
without a display.
"""

import contextlib
import datetime
import hashlib
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time

from ledgerferry import findfiles

APP_TITLE = "LedgerFerry"
CLI_EXE = "ledgerferry-cli.exe"
POLL_MS = 100
SECTION_PAD = (8, 4, 8, 6)
HEADER = ("Copies everything out of a QuickBooks Desktop company file — "
          "read-only — and checks it is complete.")
AUTO_RECOVER_TEXT = "Recover automatically if QuickBooks crashes"
AUTO_RECOVER_HELP = ("LedgerFerry closes QuickBooks' error dialog (choosing "
                     "Don't Send) and restarts QuickBooks for you.")

# What the window remembers between launches, per Windows user
# (`paths.user_data_dir()`): never record content.
SETTINGS_FILE = "window-settings.json"
# The window's own log, saved into the run's folder when a run ends.
WINDOW_LOG = "ledgerferry-window.log"
# How long Stop waits for the run to end on its own (it finishes the request
# QuickBooks is answering, then ends its session) before ending the process.
STOP_GRACE_MS = 45000

BANNERS = {
    0: "Everything was extracted and verified.",
    1: ("Finished, but something did not match or could not be read — see "
        "the summary below and Details."),
    2: "The run could not start or stopped early — see Details.",
    3: "Stopped by the read-only safety check — nothing was read.",
    4: "QuickBooks is not ready — run Check for details.",
    5: "That folder or company file cannot be used — see Details.",
    6: "Could not connect to QuickBooks — nothing was read.",
}
UNKNOWN_BANNER = "The run ended unexpectedly — see Details."
CHECK_ERROR_BANNER = ("The check itself could not run — see Details. You can "
                      "still try Start.")
# Exit 1 whose only reasons are the ones measured on Intuit's sample company
# file (`finished_with_notes`): the Audit Trail report's own verification.
NOTES_BANNER = ("Finished with notes — QuickBooks' Audit Trail report could "
                "not be fully verified; every record count and accounting "
                "check matched QuickBooks. See Details for the exact lines.")
# After a run that wrote its CSV files (exit 0 or 1), one more line: Excel's
# import keeps a cell such as `=...` as text, where a double-click on the
# file would evaluate it.
CSV_NOTE = "Open the CSV files in Excel with Data → From Text/CSV."
STOPPED_BANNER = ("Stopped. What was copied so far is kept — click Resume "
                  "this run to pick up where it stopped.")
STOPPED_EMPTY_BANNER = "Stopped before anything was copied."
# Exit 6 for a program and company file that connected before: not the
# permission (that is granted), so not the first-run steps.
NOT_REACHED_TEXT = (
    "LedgerFerry has connected to this company file before, so the "
    "permission is in place. QuickBooks did not answer this time. Check "
    "that:\n"
    "• QuickBooks is not showing a dialog or message that waits for an "
    "answer;\n"
    "• the company file is not open in multi-user mode, or on another PC;\n"
    "• QuickBooks was not started with \"Run as administrator\";\n"
    "• Check (section 3) shows the QuickBooks service running.\n"
    "Then click Start again. Details names the cause and the QuickBooks "
    "log files to read.")

STEP_NAMES = {
    1: "Counting records",
    2: "Reading records",
    3: "Reading QuickBooks reports",
    4: "Checking completeness",
}
STEP_COUNT = len(STEP_NAMES)

HELP_TITLE = "First-time setup"
HELP_STEPS = (
    "Do this once on each PC, and again after installing a new LedgerFerry "
    "(QuickBooks asks again for every new copy of the program).",
    "1. Open QuickBooks normally — not with \"Run as administrator\".",
    "2. Open the company file you want to copy, in single-user mode "
    "(File → Switch to Single-user Mode).",
    "3. Log in as Admin when QuickBooks asks.",
    "4. In LedgerFerry, choose that company file and click Start.",
    "5. QuickBooks shows its \"Application permission\" window (if you do "
    "not see it, click QuickBooks in the taskbar). Choose \"Yes, always "
    "allow access; even when my QuickBooks isn't running\".",
    "6. The box where you type yes stays greyed out until you click the "
    "green link at the bottom: \"Learn more about permissions of "
    "applications that integrates with QuickBooks\". Click it, then type "
    "yes in the box.",
    "7. Click Continue, then Done.",
    "After that, LedgerFerry can open the company file by itself, even "
    "with QuickBooks closed. A full run can take an hour or more; QuickBooks "
    "may crash a few times on the way — LedgerFerry restarts it and "
    "carries on.",
)
FIRST_RUN_QUESTION = (
    "LedgerFerry has not connected to QuickBooks from this PC yet, and "
    "QuickBooks is not running.\n\nThe first time, QuickBooks must be open "
    "so it can ask you to allow LedgerFerry:\n\n"
    + "\n".join(HELP_STEPS[1:8]))


# ---------------------------------------------------------------------------
# Pure functions
# ---------------------------------------------------------------------------

# The line `ledgerferry extract` prints once its CSV files are written
# (`cli.export_csv`: "csv: 3 files, 12 rows under ...").
_CSV_WRITTEN_RE = re.compile(r"^csv: \d+ files?, ")


def wrote_csv(line):
    """True for the child's "CSV files written" line."""
    return bool(_CSV_WRITTEN_RE.match(line.strip()))


def banner_for(code, stopped=False, csv_written=False, resumable=True):
    """The result banner for a child's exit code (or for a run the user
    stopped, whatever code the ended process reports: with something to
    resume, or before anything was copied). The Excel note is added only
    when the run wrote CSV files. Never an exit code: an unknown one reads
    as "ended unexpectedly"."""
    if stopped:
        return STOPPED_BANNER if resumable else STOPPED_EMPTY_BANNER
    if code in (0, 1) and csv_written:
        return BANNERS[code] + "\n" + CSV_NOTE
    return BANNERS.get(code, UNKNOWN_BANNER)


# The exit-1 reasons measured on Intuit's sample company file (the full GUI
# run of 2026-11-30): QuickBooks' Audit Trail report crashed QuickBooks
# repeatedly, so some of its slices came back empty, without a readable
# subtitle, errored, or with the column set not measured to the end. Nothing
# else -- no count mismatch, no cross-check failure, no other report type --
# may be in an exit-1 manifest for it to read as "finished with notes".
NOTE_REPORT_TYPES = frozenset({"AuditTrail"})
NOTE_REASONS = frozenset({
    "columns_unmeasured", "report_empty_where_records_exist",
    "report_filter_subtitle_unreadable", "report_slices_errored"})


def _int(value):
    return isinstance(value, int) and not isinstance(value, bool)


def _note_types(manifest):
    """Every report type the note reasons concern (their own recomputing
    helpers in `extract`)."""
    from ledgerferry import extract
    names = set(extract.unmeasured_column_types(manifest))
    names |= set(extract.report_empty_types(manifest))
    names |= set(extract.report_filter_types(manifest, "unreadable"))
    for name, item in (manifest.get("report_types") or {}).items():
        counts = extract.report_status_counts(None, {name: item})
        if counts.get("error"):
            names.add(name)
    return names


def finished_with_notes(manifest, csv_written):
    """True for an exit-1 run whose only reasons are the measured Audit
    Trail ones (`NOTE_REASONS` on `NOTE_REPORT_TYPES`): a full run, every
    compared record count matched (at least one compared), no cross-check
    failure (Journal, posting pass, trial balances), every unexpected error
    entry on the Audit Trail report, and the CSV files written. Anything
    else, or a manifest that cannot be read this far, is False."""
    if not csv_written or not isinstance(manifest, dict):
        return False
    rec = manifest.get("reconcile")
    if (not isinstance(rec, dict) or rec.get("restrictions")
            or rec.get("mismatched") or not _int(rec.get("matched"))
            or rec.get("matched") <= 0):
        return False
    try:
        from ledgerferry import extract
        if extract.crosscheck_failures(manifest):
            return False
        reasons = set(extract.unverified_claims(manifest))
        # The notes must be there (an exit 1 with none of them is something
        # else) and be nothing but them.
        if not reasons or not reasons <= NOTE_REASONS:
            return False
        if not _note_types(manifest) <= NOTE_REPORT_TYPES:
            return False
    except Exception:  # noqa: BLE001 -- an odd manifest is never "notes"
        return False
    steps = {"report:%s" % name for name in NOTE_REPORT_TYPES}
    for entry in manifest.get("errors") or []:
        if not isinstance(entry, dict):
            return False
        if entry.get("class") == "unexpected" and entry.get("step") not in steps:
            return False
    return True


def needs_a_look(manifest, csv_written):
    """What went wrong in an exit-0/1 run, in plain words (one line each;
    the exact lines are in Details)."""
    out = []
    if not csv_written:
        out.append("The spreadsheets (CSV files) were not written.")
    if not isinstance(manifest, dict):
        out.append("The run's summary file could not be read.")
        return out
    rec = manifest.get("reconcile")
    rec = rec if isinstance(rec, dict) else {}
    mismatched = [str(name) for name in rec.get("mismatched") or []]
    if mismatched:
        out.append("Record counts that do not match QuickBooks' own count: "
                   + ", ".join(mismatched) + ".")
    try:
        from ledgerferry import extract
        if extract.crosscheck_failures(manifest):
            out.append("QuickBooks' own ledger (Journal or trial balance) "
                       "does not agree with what was copied.")
        reasons = set(extract.unverified_claims(manifest))
        if "nothing_reconciled" in reasons:
            out.append("The record counts could not be compared with "
                       "QuickBooks' own count.")
        if reasons - {"nothing_reconciled"}:
            types = sorted(_note_types(manifest))
            out.append("Some QuickBooks reports could not be fully checked"
                       + (": %s." % ", ".join(readable_type(name)
                                              for name in types)
                          if types else "."))
    except Exception:  # noqa: BLE001 -- the Details lines still say it
        pass
    classes = manifest.get("error_classes")
    unexpected = classes.get("unexpected") if isinstance(classes, dict) \
        else None
    if _int(unexpected) and unexpected > 0:
        out.append("Errors while reading: %d." % unexpected)
    if not out:
        out.append("A check did not pass; the last lines in Details say "
                   "which.")
    return out


def settle_stop(code, stopped, manifest, csv_written=False):
    """(code, stopped) as the window shows them. A Stop whose interrupt
    arrived after the run had finished (exit 0/1, or a manifest that carries
    its `finished_at` verdict while the interrupt landed on the way out) is
    not a stopped run: it is shown as the finished run it was, judged by the
    manifest's own verdict (`extract.exit_code`), and 1 when the CSV files
    were not written, as `cli.run_with_csv` would have made it."""
    if not stopped:
        return code, False
    if code in (0, 1):
        return code, False
    if isinstance(manifest, dict) and manifest.get("finished_at"):
        try:
            from ledgerferry import extract
            verdict = extract.exit_code(manifest)
        except Exception:  # noqa: BLE001
            verdict = 1
        return (verdict if csv_written else 1), False
    return code, True


def outcome_banner(code, manifest=None, stopped=False, csv_written=False,
                   resumable=True):
    """`banner_for`, with exit 1 read more closely from the manifest: only
    the measured Audit Trail notes -> the "finished with notes" banner."""
    if (not stopped and code == 1
            and finished_with_notes(manifest, csv_written)):
        return NOTES_BANNER + "\n" + CSV_NOTE
    return banner_for(code, stopped, csv_written, resumable)


def check_banner(results):
    """The banner after Check: ready, or how many checks failed."""
    from ledgerferry import checks
    failed = sum(1 for result in results if result.status == checks.FAIL)
    warned = sum(1 for result in results if result.status == checks.WARN)
    if failed:
        return ("%d check%s failed — see Details for what to do."
                % (failed, "" if failed == 1 else "s"))
    if warned:
        return ("Ready, with %d note%s — see Details."
                % (warned, "" if warned == 1 else "s"))
    return "Ready: every check passed."


_CAMEL_RE = re.compile(r"(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])")


def readable_type(name):
    """`ItemInventoryAssembly` -> `Item Inventory Assembly`."""
    return _CAMEL_RE.sub(" ", str(name))


def default_output_folder(parent=None, now=None):
    """`default_extract_parent()\\<local time stamp>`, the same stamp the
    extractor uses for its own default root (`YYYYMMDD-HHMMSS`, this PC's
    clock)."""
    if parent is None:
        from ledgerferry import paths
        parent = paths.default_extract_parent()
    now = now or datetime.datetime.now()
    return os.path.join(parent, now.strftime("%Y%m%d-%H%M%S"))


def extract_args(company_file, output_folder, auto_recover=True):
    """The `ledgerferry` arguments Start runs."""
    args = ["extract", "--company-file", company_file, "--out",
            output_folder]
    if not auto_recover:
        args.append("--no-auto-recover")
    return args


def resume_args(root, auto_recover=True):
    """The `ledgerferry` arguments Resume runs. The company file is the one
    the root's manifest recorded, so none is named here."""
    args = ["extract", "--resume", root]
    if not auto_recover:
        args.append("--no-auto-recover")
    return args


def child_command(args, frozen=None, executable=None):
    """The full command line of the child process.

    From source: `<python> -P -m ledgerferry <args>` (`-P`: the working
    directory is not put on `sys.path`, so a `ledgerferry` or other module
    lying there is never imported). Frozen (the windowed exe): the console
    exe `ledgerferry-cli.exe` next to it.
    """
    frozen = getattr(sys, "frozen", False) if frozen is None else frozen
    executable = executable or sys.executable
    if frozen:
        return [os.path.join(os.path.dirname(executable), CLI_EXE)] + list(args)
    return [executable, "-P", "-m", "ledgerferry"] + list(args)


def child_cwd(home=None):
    """The child's working directory: the user's home folder (a folder of
    their own, not wherever the window happened to be started from), or None
    (inherit) when it does not exist."""
    home = home or os.path.expanduser("~")
    return home if os.path.isdir(home) else None


def output_warning(folder, environ=None):
    """The line shown under the output folder field: the check's OneDrive
    warning when `folder` lies in OneDrive, else ""."""
    from ledgerferry import checks
    if not folder.strip():
        return ""
    result = checks.check_output_folder(folder.strip(), environ)
    return result.detail if result.status == checks.WARN else ""


def child_env(base=None):
    """The child's environment: unbuffered UTF-8 output, so lines arrive as
    they are printed and decode the same everywhere, and the stop line read
    from stdin (`cli.STOP_ENV`), so Stop can end the run cleanly."""
    from ledgerferry import cli
    env = dict(os.environ if base is None else base)
    env["PYTHONUNBUFFERED"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env[cli.STOP_ENV] = "1"
    return env


def child_running(child):
    """True while `child` (a Popen, or None) has not exited. Stop asks it
    twice, before and after its confirm dialog: the run can end while the
    dialog is open, and a run that ended on its own is not "stopped"."""
    return child is not None and child.poll() is None


def ask_child_to_stop(child):
    """Ask a running child to stop cleanly: one `stop` line on its stdin
    (`cli.watch_for_stop`), so the run ends its QuickBooks session itself.
    True when the line was sent; otherwise (no stdin pipe, a closed one)
    the child is terminated at once and the answer is False."""
    from ledgerferry import cli
    stdin = getattr(child, "stdin", None)
    if stdin is not None:
        try:
            stdin.write(cli.STOP_LINE.encode("ascii") + b"\n")
            stdin.flush()
            return True
        except (OSError, ValueError):
            pass
    with contextlib.suppress(OSError):
        child.terminate()
    return False


def is_default_output(value, stamped):
    """True while the output field still holds the folder the window
    stamped itself (so Start stamps a new one). Only a real change of the
    text counts as the user's choice -- Tab, Ctrl+C or arrow keys do not."""
    return os.path.normcase(value.strip()) == os.path.normcase(stamped)


def _key(path):
    return os.path.normcase(os.path.abspath(path.strip()))


def plan_output(value, stamped, used=(), listdir=os.listdir, root_state=None):
    """Which folder Start writes into: `(kind, folder)`.

    * `("fresh", parent)` -- the field holds the window's own stamp or is
      empty, or names a folder an earlier run of this window wrote into
      that is not empty: Start stamps a new folder under `parent`.
    * `("use", folder)` -- a new or empty folder (also one an earlier run
      was refused on, which created nothing).
    * `("resume", folder)` -- an unfinished extract (its checkpoint): the
      window offers Resume, never a second run inside it.
    * `("root", folder)` -- a finished extract: refused, a new run is never
      made inside another one.
    * `("not-empty", folder)` -- any other folder with something in it:
      never used silently; the window asks first.

    `used` holds the folders earlier runs (Start or Resume) of this window
    wrote into; `root_state` is `extract_root_state`'s seam.
    """
    text = value.strip()
    if not text or is_default_output(text, stamped):
        return "fresh", os.path.dirname(stamped)
    folder = os.path.abspath(text)
    try:
        holds = bool(listdir(folder))
    except FileNotFoundError:
        holds = False
    except OSError:
        holds = os.path.lexists(folder)
    if not holds:
        return "use", folder
    state = (root_state or extract_root_state)(folder)
    if state == "resumable":
        return "resume", folder
    if _key(folder) in {_key(path) for path in used}:
        return "fresh", os.path.dirname(folder)
    if state == "root":
        return "root", folder
    return "not-empty", folder


def extract_root_state(folder):
    """"resumable" (a checkpoint, the run not finished), "root" (another
    extract: a finished one, or its files), or None."""
    def has(name):
        return os.path.exists(os.path.join(folder, name))
    if has("checkpoint.json"):
        manifest = read_manifest(folder)
        finished = isinstance(manifest, dict) and bool(
            manifest.get("finished_at"))
        return "root" if finished else "resumable"
    if has("manifest.json") or has("json"):
        return "root"
    return None


def start_problem(company_file, output_folder):
    """Why Start cannot run yet, or None. Only the obvious, so the user is
    told before a child starts; the command line judges everything else."""
    if not company_file.strip():
        return "Choose the company file (.QBW) first."
    if not output_folder.strip():
        return "Choose an output folder first."
    return None


def step_text(step):
    """`Step 2 of 4: Reading records`, or the line before the first step."""
    if step in STEP_NAMES:
        return "Step %d of %d: %s" % (step, STEP_COUNT, STEP_NAMES[step])
    return "Starting — connecting to QuickBooks…"


def format_elapsed(seconds):
    """`4:09`, or `1:05:09` from an hour on."""
    seconds = max(int(seconds), 0)
    hours, rest = divmod(seconds, 3600)
    minutes, secs = divmod(rest, 60)
    if hours:
        return "%d:%02d:%02d" % (hours, minutes, secs)
    return "%d:%02d" % (minutes, secs)


def estimate_text(minutes):
    """The run's rough estimate in plain words, or "" without one."""
    if minutes is None:
        return ""
    if minutes < 90:
        return "about %d min" % max(int(round(minutes)), 1)
    return "about %.1f hours" % (minutes / 60.0)


# The run's own estimate lines (`extract.report_plan_lines`).
_ESTIMATE_ALL_RE = re.compile(r"^plan: rough estimate .*~(\d+(?:\.\d+)?) h in all")
_ESTIMATE_REPORTS_RE = re.compile(
    r"^plan: rough estimate (\d+) min for the reports")
# `[Customer] label: 12 records, 0.3s`, `[AuditTrail] m202401: 9 rows, 1.2s`:
# a record or report slice. A type name starts upper case; the run's own
# section headers (`[host]`, `[reports]`) are lower case.
_TYPE_LINE_RE = re.compile(r"^\[([A-Z][A-Za-z0-9]{0,39})\] ")
_STEP4_PREFIXES = ("reconcile:", "errors:", "manifest:", "csv:")
CRASH_PREFIX = "!! CRASHED: QuickBooks is showing"
# `extract.LEFTOVER_BOX_LINE`: a "QBW.EXE - ..." box still on screen.
LEFTOVER_BOX_PREFIX = "!! CRASHED earlier: QuickBooks left Windows'"
LEFTOVER_BOX_TEXT = ("Windows left a message titled \"... QBW.EXE - ...\" on screen "
                     "after a QuickBooks crash. Click OK on it; it is harmless.")


class RunProgress:
    """What the child's lines say about where a run is.

    `step` (None before the first one, then 1..4) only moves forward: a
    line that maps to nothing, or to an earlier step, keeps the last one.
    While the run counts the company file (`baseline: counting` up to
    `baseline: counted`) every line is step 1, because the count prints the
    same `[host]`/`[company]` headers the record phase does.
    """

    def __init__(self):
        self.step = None
        self.counting = False
        self.estimate_minutes = None
        self.crashes = 0
        self.leftover_box = False
        self.connected = False
        self.working_on = ""

    def _step_of(self, line):
        if line.startswith("baseline: counting"):
            self.counting = True
            return 1
        if line.startswith("baseline: counted"):
            self.counting = False
            return 1
        if self.counting:
            return 1
        if line in ("[host]", "[company]"):
            return 2
        if line == "[reports]":
            return 3
        if line.startswith(_STEP4_PREFIXES):
            return 4
        return None

    def feed(self, line):
        """Read one line; True when something shown changed."""
        line = line.strip()
        if not line:
            return False
        before = (self.step, self.estimate_minutes, self.crashes,
                  self.working_on)
        match = _ESTIMATE_ALL_RE.match(line)
        if match:
            self.estimate_minutes = float(match.group(1)) * 60.0
        else:
            match = _ESTIMATE_REPORTS_RE.match(line)
            if match and self.estimate_minutes is None:
                self.estimate_minutes = float(match.group(1))
        if line.startswith(CRASH_PREFIX):
            self.crashes += 1
        if line.startswith(LEFTOVER_BOX_PREFIX):
            self.leftover_box = True
        step = self._step_of(line)
        if step is not None and (self.step is None or step > self.step):
            self.step = step
        if self.step is not None:
            # A step line means the session opened.
            self.connected = True
        match = _TYPE_LINE_RE.match(line)
        if match and self.step in (2, 3) and not self.counting:
            self.working_on = match.group(1)
        elif self.step == 4:
            self.working_on = ""
        return before != (self.step, self.estimate_minutes, self.crashes,
                          self.working_on)

    def detail_text(self, elapsed):
        """The line under the step: time so far, the estimate, the type
        being read and the crashes recovered."""
        parts = ["Time so far %s" % format_elapsed(elapsed)]
        estimate = estimate_text(self.estimate_minutes)
        if estimate:
            parts.append("the run's rough estimate: %s in all" % estimate)
        if self.working_on:
            parts.append("now: %s" % readable_type(self.working_on))
        text = " · ".join(parts)
        if self.crashes:
            text += ("\nQuickBooks crashed %d time%s; LedgerFerry restarted "
                     "it and carried on." % (self.crashes,
                                             "" if self.crashes == 1 else "s"))
        return text


def read_manifest(folder):
    """The run's `manifest.json` as a dict, or None (missing, unreadable,
    not an object)."""
    try:
        with open(os.path.join(folder, "manifest.json"),
                  encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return None
    return data if isinstance(data, dict) else None


def _count(value):
    return value if isinstance(value, int) and not isinstance(value, bool) \
        else None


def run_summary(manifest, folder, csv_dir=None, problems=()):
    """Plain lines about a finished run, from its manifest: records copied,
    record types that matched / did not match QuickBooks' own count, what
    needs a look (`problems`, from `needs_a_look`), and where the files
    are."""
    lines = []
    if isinstance(manifest, dict):
        types = manifest.get("types")
        records = _count(manifest.get("records_total"))
        if records is None and isinstance(types, dict):
            records = sum(_count(item.get("records")) or 0
                          for item in types.values() if isinstance(item, dict))
        if records is not None:
            kinds = len(types) if isinstance(types, dict) else 0
            lines.append("Records copied: {:,}{}.".format(
                records, " in %d record type%s" % (kinds, _s(kinds))
                if kinds else ""))
        rec = manifest.get("reconcile")
        if isinstance(rec, dict):
            mismatched = [str(name) for name in rec.get("mismatched") or []]
            excused = rec.get("excused") or []
            matched, total = _count(rec.get("matched")), _count(rec.get("total"))
            if rec.get("restrictions"):
                lines.append("Record counts were not compared with QuickBooks "
                             "(only part of the file was read).")
            elif total:
                text = ("Matched QuickBooks' own count: %d of %d record "
                        "type%s" % (matched or 0, total, _s(total)))
                if excused:
                    text += " (%d could not be compared)" % len(excused)
                lines.append(text + ".")
                lines.append("Did not match: %s." % (", ".join(mismatched)
                                                     if mismatched else "none"))
            else:
                lines.append("Record counts could not be compared with "
                             "QuickBooks' own count.")
    if problems:
        lines.append("Needs a look (see Details):")
        lines.extend("• " + problem for problem in problems)
    lines.append("Saved in: %s" % folder)
    if csv_dir:
        lines.append("Spreadsheets (CSV): %s" % csv_dir)
    return lines


def _s(count):
    return "" if count == 1 else "s"


def is_resumable(folder):
    """True when `folder` holds a run that `--resume` continues: its
    checkpoint, and a manifest that does not say the run finished."""
    return bool(folder) and extract_root_state(folder) == "resumable"


def has_content(folder):
    """True when `folder` exists and holds something (a run wrote into it)."""
    try:
        return bool(folder) and bool(os.listdir(folder))
    except OSError:
        return False


def save_window_log(folder, text, now=None):
    """Append the window's log to `<folder>\\ledgerferry-window.log`; the
    path, or None. Only into a folder a run of LedgerFerry made (it holds
    the run's manifest or checkpoint): never into a folder the run refused,
    which may be someone else's."""
    if not folder or not text.strip():
        return None
    if not any(os.path.isfile(os.path.join(folder, name))
               for name in ("manifest.json", "checkpoint.json")):
        return None
    path = os.path.join(folder, WINDOW_LOG)
    stamp = (now or datetime.datetime.now()).strftime("%Y-%m-%d %H:%M:%S")
    try:
        with open(path, "a", encoding="utf-8", newline="\n") as handle:
            handle.write("==== window log saved %s\n" % stamp)
            handle.write(text.rstrip("\n") + "\n")
    except OSError:
        return None
    return path


# -- finding the company file -------------------------------------------------

FIND_HINT = ("The QuickBooks company file (.QBW) to copy. Nothing in it is "
             "changed.\nNot sure where it is? Click Find my company "
             "files…")
FIND_BUTTON_TEXT = "Find my company files…"
FIND_SEARCHING ="Looking for QuickBooks company files on this PC…"
FIND_NONE_TEXT = (
    "No QuickBooks company file (.QBW) was found in the usual places on "
    "this PC.\n\nIf you know where it is, click Browse… in the window to "
    "look for it yourself. If you do not, open QuickBooks and choose File → "
    "Open or Restore Company: it shows the location of the company file.")
FIND_PARTIAL_TEXT = ("The search stopped early, so this list may not be "
                     "complete. Browse… finds a file that is not listed.")
FIND_TIMEOUT_TEXT = ("The search is taking too long (a drive may not be "
                     "answering). Click Browse… to look for the file "
                     "yourself, or Find my company files… to try again.")
# How long past the search's own time limit the window waits for a search
# stuck in one slow folder listing (a sleeping USB disk) before it gives the
# Find button back.
FIND_GRACE_SECONDS = 10
FIND_AGAIN_TEXT = "Search again"
FIND_USE_ONE_TEXT = "Use it"
FIND_CHOOSE_TEXT = ("Select the company file to copy, then click Use this "
                    "file. Nothing in it is read or changed.")


def browse_start_folder(company_file, environ=None, is_dir=os.path.isdir,
                        profile=None):
    """The folder Browse… opens in: the remembered company file's folder,
    else QuickBooks' default company folder, else the user's profile (None
    when none exists, so the dialog uses its own default)."""
    folder = os.path.dirname((company_file or "").strip())
    if folder and is_dir(folder):
        return folder
    default = findfiles.qb_default_folder(environ)
    if is_dir(default):
        return default
    if profile is None:
        profile = ((os.environ if environ is None else environ)
                   .get("USERPROFILE") or os.path.expanduser("~"))
    return profile if profile and is_dir(profile) else None


def size_text(size):
    """A file size a person reads: 640 KB, 12.5 MB, 1.2 GB."""
    if size < 1024 * 1024:
        return "%d KB" % max(1, -(-size // 1024))
    if size < 1024 ** 3:
        return "%.1f MB" % (size / 1024 ** 2)
    return "%.1f GB" % (size / 1024 ** 3)


def found_row(item):
    """One chooser row: name, folder, last modified, size. A modified time
    Windows cannot show (negative, far in the future) reads "unknown"."""
    try:
        modified = datetime.datetime.fromtimestamp(item.modified).strftime(
            "%Y-%m-%d %H:%M")
    except (OSError, OverflowError, ValueError, TypeError):
        modified = "unknown"
    return (item.name, item.folder, modified, size_text(item.size))


def find_note(result):
    """The line under the company field when a search ends."""
    count = len(result.found)
    if not count:
        return "No company file found. Click Browse… to look for it."
    if count == 1:
        return ("Found one company file: %s — click Use it to choose it."
                % result.found[0].path)
    return ("Found %d company files — click Find my company files… to "
            "choose." % count)


# -- the manual-exports checklist -------------------------------------------

CHECKLIST_TITLE = "Manual exports (things QuickBooks' SDK cannot give)"
CHECKLIST_BUTTON_TEXT = "Manual exports checklist…"
CHECKLIST_INTRO = (
    "QuickBooks' SDK cannot give these nine things, so you export them by "
    "hand from QuickBooks into the folder below. Select an item to see how. "
    "LedgerFerry checks each file as it arrives; it never clicks or types "
    "anything in QuickBooks, and none of these steps changes your company "
    "file.")
CHECKLIST_PICK_TITLE = "Choose the folder of a finished run"
CHECKLIST_NOTE_PROMPT = ("Mark as not needed / empty.\n\nAn optional short "
                         "note (for example \"the list is empty\"):")
CHECKLIST_ACL_NOTE = (
    "Note: the manual-exports folder has permissions of its own instead of "
    "the extract folder's (readable only by you). Check who can read it.")
# How often the open checklist looks at the folder again.
CHECKLIST_SCAN_MS = 3000


def checklist_button_text(statuses):
    """The result row's button: `Manual exports checklist… (4 of 9 done)`."""
    from ledgerferry import manualexports
    if not statuses:
        return CHECKLIST_BUTTON_TEXT
    return "%s (%s)" % (CHECKLIST_BUTTON_TEXT,
                        manualexports.progress_text(statuses))


def checklist_row(status):
    """One checklist row: `1. Verify Data result`, `To do`."""
    from ledgerferry import manualexports
    return ("%d. %s" % (status.item.number, status.item.title),
            manualexports.STATUS_TEXT[status.status])


def checklist_detail(status):
    """The text under the list for a selected item: its status, what was
    found or is wrong (names and verdicts only), then how to export it."""
    from ledgerferry import manualexports
    item = status.item
    lines = ["%d. %s — %s" % (item.number, item.title,
                              manualexports.STATUS_TEXT[status.status])]
    lines += status.details
    if status.note:
        lines.append("Your note: " + status.note)
    return "\n".join(lines) + "\n\n" + manualexports.describe(item)


# -- remembered settings ----------------------------------------------------

DEFAULT_SETTINGS = {"company_file": "", "output_parent": "",
                    "help_shown": False, "connected": []}


def settings_path():
    from ledgerferry import paths
    return os.path.join(paths.user_data_dir(), SETTINGS_FILE)


def load_settings(path):
    """The remembered settings. A missing, unreadable or malformed file,
    or a value of the wrong type, gives the default for it: never an
    error."""
    settings = {key: (list(value) if isinstance(value, list) else value)
                for key, value in DEFAULT_SETTINGS.items()}
    if not path:
        return settings
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return settings
    if not isinstance(data, dict):
        return settings
    for key, default in DEFAULT_SETTINGS.items():
        value = data.get(key)
        if isinstance(default, list):
            if isinstance(value, list):
                settings[key] = [item for item in value
                                 if isinstance(item, str)]
        elif isinstance(value, type(default)):
            settings[key] = value
    return settings


def save_settings(path, settings):
    """Write the settings (temp file, then replace). True on success; a
    failure is ignored (the window works without them)."""
    if not path:
        return False
    temp = path + ".tmp"
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(temp, "w", encoding="utf-8", newline="\n") as handle:
            json.dump({key: settings.get(key, default) for key, default
                       in DEFAULT_SETTINGS.items()}, handle, indent=2)
            handle.write("\n")
        os.replace(temp, path)
    except OSError:
        with contextlib.suppress(OSError):
            os.remove(temp)
        return False
    return True


def program_identity(executable=None, frozen=None, stat=os.stat):
    """What QuickBooks' permission is bound to: the program that connects.

    Frozen, that is the console exe the window runs (`child_command`), by
    path, size and modification time -- a rebuilt or updated exe needs the
    permission again. From source, the interpreter's path."""
    frozen = getattr(sys, "frozen", False) if frozen is None else frozen
    program = child_command([], frozen=frozen, executable=executable)[0]
    identity = os.path.normcase(os.path.abspath(program))
    if frozen:
        try:
            info = stat(program)
            identity += "|%d|%d" % (info.st_size, int(info.st_mtime))
        except OSError:
            identity += "|?"
    return identity


def connection_key(identity, company_file):
    """The remembered "this program connected to this company file" fact,
    as a hash (no path is stored for it)."""
    text = identity + "\n" + _key(company_file)
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def needs_first_run_prompt(connected_before, quickbooks_running):
    """Ask before Start only when this program never connected to this file
    AND QuickBooks is known not to be running (unknown: do not ask)."""
    return not connected_before and quickbooks_running is False


def quickbooks_running(probe=None):
    """True/False from the process list (read-only, as Check reads it), or
    None when it could not be read."""
    try:
        if probe is None:
            from ledgerferry import extract
            probe = extract.integrity_probe
        found = probe()
    except Exception:  # noqa: BLE001 -- unknown, never a crash
        return None
    if not isinstance(found, dict) or not found.get("enumerated", True):
        return None
    return bool(found.get("quickbooks"))


# ---------------------------------------------------------------------------
# The window
# ---------------------------------------------------------------------------

class App:
    def __init__(self, root, settings_file=None, persist=True,
                 auto_find=True):
        import tkinter as tk
        from tkinter import font, ttk

        self.tk = tk
        self.root = root
        self.queue = queue.Queue()
        self.child = None
        self.stopped = False
        self.closing = False
        self.busy = False
        self.last_folder = None
        self.used_folders = []
        self.progress_state = RunProgress()
        self.run_started = None
        self.run_company = None
        self.details_shown = False
        self.log_mark = "1.0"
        self.help_window = None
        self.checklist_window = None
        self.summary_lines = []
        self.persist = persist
        self.settings_file = (settings_file if settings_file is not None
                              else (settings_path() if persist else None))
        self.settings = load_settings(self.settings_file)

        root.title(APP_TITLE)
        root.minsize(620, 520)
        if getattr(sys, "frozen", False):
            # The exe carries the icon; harmless when it cannot be read.
            with contextlib.suppress(Exception):
                root.iconbitmap(default=sys.executable)
        for name in ("TkDefaultFont", "TkTextFont", "TkFixedFont"):
            with contextlib.suppress(Exception):
                font.nametofont(name).configure(size=10)
        bold = font.nametofont("TkDefaultFont").copy()
        bold.configure(weight="bold")
        title_font = font.nametofont("TkDefaultFont").copy()
        title_font.configure(weight="bold", size=14)
        self.bold = bold
        hint = {"foreground": "gray30"}

        outer = ttk.Frame(root, padding=12)
        outer.grid(row=0, column=0, sticky="nsew")
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)
        self.outer = outer

        # -- header ---------------------------------------------------------
        head = ttk.Frame(outer)
        head.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        head.columnconfigure(0, weight=1)
        ttk.Label(head, text=APP_TITLE, font=title_font).grid(
            row=0, column=0, sticky="w")
        self.header_label = ttk.Label(head, text=HEADER, wraplength=480)
        self.header_label.grid(row=1, column=0, sticky="w")
        self.help_button = ttk.Button(head, text="Help / First-time setup",
                                      command=self.show_help)
        self.help_button.grid(row=0, column=1, rowspan=2, sticky="ne")

        # -- 1 company file -------------------------------------------------
        remembered_company = self.settings["company_file"]
        self.company = tk.StringVar(value=remembered_company)
        sec1 = ttk.LabelFrame(outer, text=" 1  Company file ",
                              padding=SECTION_PAD)
        sec1.grid(row=1, column=0, sticky="ew", pady=3)
        sec1.columnconfigure(0, weight=1)
        self.company_hint = ttk.Label(sec1, text=FIND_HINT, justify="left",
                                      **hint)
        self.company_hint.grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Entry(sec1, textvariable=self.company).grid(
            row=1, column=0, sticky="ew", padx=(0, 6), pady=(4, 0))
        ttk.Button(sec1, text="Browse…", command=self.browse_company).grid(
            row=1, column=1, pady=(4, 0))
        find_row = ttk.Frame(sec1)
        find_row.grid(row=2, column=0, sticky="w", pady=(4, 0))
        self.find_button = ttk.Button(find_row, text=FIND_BUTTON_TEXT,
                                      command=self.find_files)
        self.find_button.grid(row=0, column=0, sticky="w")
        # Shown only while the start-up search found exactly one file.
        self.use_found_button = ttk.Button(find_row, text=FIND_USE_ONE_TEXT,
                                           command=self.use_found_one)
        self.use_found_button.grid(row=0, column=1, sticky="w", padx=(6, 0))
        self.use_found_button.grid_remove()
        self.find_note = tk.StringVar(value="")
        self.find_note_label = ttk.Label(sec1, textvariable=self.find_note,
                                         wraplength=520, **hint)
        self.find_note_label.grid(row=3, column=0, columnspan=2, sticky="w")
        self.finding = False
        self.found_window = None
        # The last search that found something (the start-up one included):
        # Find shows it at once, with Search again in the chooser.
        self.found_result = None
        self.find_token = 0

        # -- 2 where to save ------------------------------------------------
        self.stamped_output = default_output_folder(self._output_parent())
        self.output = tk.StringVar(value=self.stamped_output)
        sec2 = ttk.LabelFrame(outer, text=" 2  Where to save ",
                              padding=SECTION_PAD)
        sec2.grid(row=2, column=0, sticky="ew", pady=3)
        sec2.columnconfigure(0, weight=1)
        ttk.Label(sec2, text="A new, empty folder. Each Start makes a new "
                             "dated folder unless you choose an empty one.",
                  **hint).grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Entry(sec2, textvariable=self.output).grid(
            row=1, column=0, sticky="ew", padx=(0, 6), pady=(4, 0))
        ttk.Button(sec2, text="Browse…", command=self.browse_output).grid(
            row=1, column=1, pady=(4, 0))
        self.output_note = tk.StringVar(value="")
        self.output_note_label = ttk.Label(
            sec2, textvariable=self.output_note, foreground="firebrick",
            wraplength=520)
        self.output_note_label.grid(row=2, column=0, columnspan=2,
                                    sticky="w")
        self.output.trace_add("write", self._output_changed)
        self._output_changed()

        # -- 3 check --------------------------------------------------------
        sec3 = ttk.LabelFrame(outer, text=" 3  Check (optional) ",
                              padding=SECTION_PAD)
        sec3.grid(row=3, column=0, sticky="ew", pady=3)
        sec3.columnconfigure(1, weight=1)
        self.check_button = ttk.Button(sec3, text="Check",
                                       command=self.run_check)
        self.check_button.grid(row=0, column=0, sticky="w")
        ttk.Label(sec3, text="Checks that this PC and QuickBooks are ready. "
                             "Reads nothing from the company file.",
                  **hint).grid(row=0, column=1, sticky="w", padx=(8, 0))

        # -- 4 start --------------------------------------------------------
        sec4 = ttk.LabelFrame(outer, text=" 4  Start ",
                              padding=SECTION_PAD)
        sec4.grid(row=4, column=0, sticky="ew", pady=3)
        sec4.columnconfigure(0, weight=1)
        ttk.Label(sec4, text="Copies everything, read-only. A full run can "
                             "take an hour or more; you can keep working.",
                  **hint).grid(row=0, column=0, sticky="w")
        buttons = ttk.Frame(sec4)
        buttons.grid(row=1, column=0, sticky="w", pady=(6, 4))
        self.start_button = ttk.Button(buttons, text="Start",
                                       command=self.start)
        self.stop_button = ttk.Button(buttons, text="Stop",
                                      command=self.stop, state="disabled")
        self.resume_button = ttk.Button(buttons,
                                        text="Resume a stopped run…",
                                        command=self.resume)
        self.checklist_pick_button = ttk.Button(
            buttons, text=CHECKLIST_BUTTON_TEXT,
            command=self.choose_checklist)
        for column, button in enumerate((self.start_button, self.stop_button,
                                         self.resume_button,
                                         self.checklist_pick_button)):
            button.grid(row=0, column=column, padx=(0, 6))
        self.auto_recover = tk.BooleanVar(value=True)
        ttk.Checkbutton(sec4, text=AUTO_RECOVER_TEXT,
                        variable=self.auto_recover).grid(
            row=2, column=0, sticky="w")
        ttk.Label(sec4, text=AUTO_RECOVER_HELP, **hint).grid(
            row=3, column=0, sticky="w", padx=(22, 0))

        # -- progress -------------------------------------------------------
        prog = ttk.Frame(outer)
        prog.grid(row=5, column=0, sticky="ew", pady=(8, 0))
        prog.columnconfigure(0, weight=1)
        self.progress = tk.StringVar(value="Ready.")
        self.progress_detail = tk.StringVar(value="")
        ttk.Label(prog, textvariable=self.progress, font=bold).grid(
            row=0, column=0, sticky="w")
        self.progress_detail_label = ttk.Label(
            prog, textvariable=self.progress_detail, wraplength=520)
        self.progress_detail_label.grid(row=1, column=0, sticky="w")
        self.bar = ttk.Progressbar(prog, mode="indeterminate")
        self.bar.grid(row=2, column=0, sticky="ew", pady=(4, 0))
        self.bar.grid_remove()          # shown only while something runs

        # -- result ---------------------------------------------------------
        result = ttk.Frame(outer)
        result.grid(row=6, column=0, sticky="ew", pady=(8, 0))
        result.columnconfigure(0, weight=1)
        self.banner = tk.StringVar(value="")
        self.banner_label = ttk.Label(result, textvariable=self.banner,
                                      font=bold, wraplength=520)
        self.banner_label.grid(row=0, column=0, sticky="ew")
        self.summary = tk.StringVar(value="")
        self.summary_label = ttk.Label(result, textvariable=self.summary,
                                       wraplength=520, justify="left")
        self.summary_label.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        actions = ttk.Frame(result)
        actions.grid(row=2, column=0, sticky="w", pady=(6, 0))
        self.csv_button = ttk.Button(actions, text="Open spreadsheets (CSV)",
                                     command=self.open_csv)
        self.open_button = ttk.Button(actions, text="Open output folder",
                                      command=self.open_output)
        self.steps_button = ttk.Button(actions, text="Show steps",
                                       command=self.show_help)
        self.continue_button = ttk.Button(actions, text="Resume this run",
                                          command=self.continue_run)
        self.checklist_button = ttk.Button(
            actions, text=CHECKLIST_BUTTON_TEXT,
            command=lambda: self.show_checklist(self.last_folder))
        self.result_buttons = (self.csv_button, self.open_button,
                               self.steps_button, self.continue_button,
                               self.checklist_button)
        for column, button in enumerate(self.result_buttons):
            button.grid(row=0, column=column, padx=(0, 6))
        self._show_result_buttons()
        for variable, label in ((self.banner, self.banner_label),
                                (self.summary, self.summary_label)):
            variable.trace_add(
                "write", lambda *_a, v=variable, w=label:
                self._shown_when_set(v, w))
            self._shown_when_set(variable, label)

        # -- details --------------------------------------------------------
        bar = ttk.Frame(outer)
        bar.grid(row=7, column=0, sticky="ew", pady=(8, 0))
        self.details_button = ttk.Button(bar, text="Show details ▸",
                                         command=self.toggle_details)
        self.details_button.grid(row=0, column=0, sticky="w")
        self.copy_button = ttk.Button(bar, text="Copy log",
                                      command=self.copy_log)
        self.copy_button.grid(row=0, column=1, sticky="w", padx=(6, 0))

        self.log_frame = ttk.Frame(outer)
        self.log_frame.columnconfigure(0, weight=1)
        self.log_frame.rowconfigure(0, weight=1)
        self.log = tk.Text(self.log_frame, height=14, wrap="word",
                           state="disabled", font="TkFixedFont")
        scroll = ttk.Scrollbar(self.log_frame, orient="vertical",
                               command=self.log.yview)
        self.log.configure(yscrollcommand=scroll.set)
        self.log.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")

        outer.bind("<Configure>", self._rewrap)
        root.protocol("WM_DELETE_WINDOW", self.close)
        root.after(POLL_MS, self.poll)
        if not self.settings["help_shown"]:
            root.after(300, self._first_launch_help)
        if auto_find and not remembered_company.strip():
            # In the background, once: the window stays usable meanwhile.
            root.after(600, lambda: self.find_files(auto=True))

    # -- small helpers ------------------------------------------------------
    def _output_parent(self):
        """The remembered output parent folder when it still exists, else
        the default (`paths.default_extract_parent()`)."""
        parent = self.settings.get("output_parent") or ""
        if parent and os.path.isdir(parent):
            return parent
        return None

    def _save_settings(self):
        if self.persist:
            save_settings(self.settings_file, self.settings)

    def _rewrap(self, event):
        width = max(event.width - 40, 200)
        for label in (self.banner_label, self.summary_label,
                      self.progress_detail_label, self.output_note_label,
                      self.find_note_label):
            label.configure(wraplength=width)
        self.header_label.configure(wraplength=max(event.width - 220, 200))

    def _output_changed(self, *_args):
        self.output_note.set(output_warning(self.output.get()))
        self._shown_when_set(self.output_note, self.output_note_label)

    @staticmethod
    def _shown_when_set(variable, label):
        """An empty label takes no room: gridded only while it has text."""
        if variable.get():
            label.grid()
        else:
            label.grid_remove()

    def _show_result_buttons(self, csv=False, open_folder=False, steps=False,
                             resume=False, checklist=False):
        for button, shown in zip(self.result_buttons,
                                 (csv, open_folder, steps, resume,
                                  checklist)):
            if shown:
                button.grid()
            else:
                button.grid_remove()

    def _first_launch_help(self):
        self.settings["help_shown"] = True
        self._save_settings()
        self.show_help()

    def append(self, line):
        self.log.configure(state="normal")
        self.log.insert("end", line.rstrip("\r\n") + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def log_text(self, start="1.0"):
        """The log from `start` (a Text index; default: all of it)."""
        return self.log.get(start, "end-1c")

    def set_busy(self, busy):
        self.busy = busy
        idle = "disabled" if busy else "normal"
        for button in (self.check_button, self.start_button,
                       self.resume_button):
            button.configure(state=idle)
        self.stop_button.configure(
            state="normal" if busy and self.child else "disabled")
        if busy:
            self.bar.grid()
            self.bar.start(15)
        else:
            self.bar.stop()
            self.bar.grid_remove()

    def connected_before(self, company_file):
        key = connection_key(program_identity(), company_file)
        return key in self.settings["connected"]

    def remember_connected(self, company_file):
        key = connection_key(program_identity(), company_file)
        if key not in self.settings["connected"]:
            self.settings["connected"] = (self.settings["connected"]
                                          + [key])[-50:]
            self._save_settings()

    # -- dialogs ------------------------------------------------------------
    def show_help(self):
        """The First-time setup steps, in their own (non-modal) window."""
        tk, root = self.tk, self.root
        from tkinter import ttk
        if self.help_window is not None:
            with contextlib.suppress(Exception):
                if self.help_window.winfo_exists():
                    self.help_window.deiconify()
                    self.help_window.lift()
                    return self.help_window
        top = tk.Toplevel(root)
        top.title("%s — %s" % (APP_TITLE, HELP_TITLE))
        top.transient(root)
        frame = ttk.Frame(top, padding=14)
        frame.grid(row=0, column=0, sticky="nsew")
        ttk.Label(frame, text=HELP_TITLE, font=self.bold).grid(
            row=0, column=0, sticky="w", pady=(0, 6))
        for row, text in enumerate(HELP_STEPS, start=1):
            ttk.Label(frame, text=text, wraplength=520, justify="left").grid(
                row=row, column=0, sticky="w", pady=2)
        ttk.Button(frame, text="Close", command=top.destroy).grid(
            row=len(HELP_STEPS) + 1, column=0, sticky="e", pady=(10, 0))
        self.help_window = top
        return top

    def _choice_window(self, title, text, ok_text, cancel_text, answer):
        """A modal-ready dialog with two named buttons; `answer` (a
        BooleanVar) is set True by the first one."""
        tk = self.tk
        from tkinter import ttk
        top = tk.Toplevel(self.root)
        top.title(title)
        top.transient(self.root)
        frame = ttk.Frame(top, padding=14)
        frame.grid(row=0, column=0, sticky="nsew")
        ttk.Label(frame, text=text, wraplength=500, justify="left").grid(
            row=0, column=0, columnspan=2, sticky="w")

        def choose(value):
            answer.set(value)
            top.destroy()
        ttk.Button(frame, text=ok_text, command=lambda: choose(True)).grid(
            row=1, column=0, sticky="e", pady=(12, 0), padx=(0, 6))
        ttk.Button(frame, text=cancel_text,
                   command=lambda: choose(False)).grid(
            row=1, column=1, sticky="e", pady=(12, 0))
        top.protocol("WM_DELETE_WINDOW", lambda: choose(False))
        frame.columnconfigure(0, weight=1)
        return top

    def ask_choice(self, title, text, ok_text, cancel_text):
        answer = self.tk.BooleanVar(value=False)
        top = self._choice_window(title, text, ok_text, cancel_text, answer)
        with contextlib.suppress(Exception):
            top.grab_set()
        self.root.wait_window(top)
        return answer.get()

    # -- buttons ------------------------------------------------------------
    def browse_company(self):
        from tkinter import filedialog
        path = filedialog.askopenfilename(
            parent=self.root, title="Choose the QuickBooks company file",
            initialdir=browse_start_folder(self.company.get()),
            filetypes=[("QuickBooks company file (*.qbw)", "*.qbw"),
                       ("All files", "*.*")])
        if path:
            self.company.set(os.path.normpath(path))

    def find_files(self, auto=False, roots=None, fresh=False):
        """Search for company files on a worker thread (metadata only; see
        `findfiles`). A manual search ends in the chooser; the automatic
        one at start-up only leaves a note under the field. A click after a
        search that found files shows those at once (`fresh` searches
        again). A search stuck past its time limit gives the button back
        (`_find_timed_out`); its late answer is then ignored."""
        from ledgerferry import paths
        if self.finding:
            return
        if (not auto and not fresh and roots is None
                and self.found_result is not None
                and self.found_result.found):
            self._show_found(self.found_result)
            return
        self.finding = True
        self.find_token += 1
        token = self.find_token
        self.find_button.configure(state="disabled")
        self.use_found_button.grid_remove()
        self.find_note.set(FIND_SEARCHING)
        self.root.after(int((findfiles.TIME_LIMIT_SECONDS
                             + FIND_GRACE_SECONDS) * 1000),
                        lambda: self._find_timed_out(token))
        remembered = self.company.get().strip()
        # Where the extracts go is never searched.
        exclude = [paths.default_extract_parent()]
        if self._output_parent():
            exclude.append(self._output_parent())

        def work():
            try:
                where = (roots if roots is not None
                         else findfiles.search_roots(remembered))
                result = findfiles.find_company_files(where, exclude=exclude)
            except Exception:           # never a traceback in a window
                result = findfiles.SearchResult([], None)
            self.queue.put(("found", (result, auto, token)))

        threading.Thread(target=work, daemon=True).start()

    def _find_timed_out(self, token):
        if not self.finding or token != self.find_token:
            return
        self.finding = False
        self.find_token += 1        # its late answer is ignored
        self.find_button.configure(state="normal")
        self.find_note.set(FIND_TIMEOUT_TEXT)

    def _found_done(self, result, auto, token=None):
        if token is not None and token != self.find_token:
            return                  # a search that timed out, answering late
        self.finding = False
        self.find_button.configure(state="normal")
        if result.found:
            self.found_result = result
        if auto:
            empty = not self.company.get().strip()
            self.find_note.set(find_note(result) if empty else "")
            if empty and len(result.found) == 1:
                self.use_found_button.grid()
            return
        self.find_note.set("")
        self._show_found(result)

    def _show_found(self, result):
        if self.found_window is not None:
            with contextlib.suppress(Exception):
                self.found_window.destroy()
        self.found_window = self._found_window(result)

    def use_found_one(self):
        """The note's Use it: the one file the start-up search found."""
        result = self.found_result
        if result is not None and len(result.found) == 1:
            self.company.set(os.path.normpath(result.found[0].path))
        self.use_found_button.grid_remove()
        self.find_note.set("")

    def _found_window(self, result):
        """The chooser of the company files a search found (or the plain
        words when it found none). Not modal."""
        tk = self.tk
        from tkinter import ttk
        top = tk.Toplevel(self.root)
        top.title("Your QuickBooks company files")
        top.transient(self.root)
        frame = ttk.Frame(top, padding=14)
        frame.grid(row=0, column=0, sticky="nsew")
        top.columnconfigure(0, weight=1)
        top.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        buttons = ttk.Frame(frame)

        if not result.found:
            ttk.Label(frame, text=FIND_NONE_TEXT, wraplength=500,
                      justify="left").grid(row=0, column=0, sticky="w")
            buttons.grid(row=1, column=0, sticky="e", pady=(12, 0))

            def browse():
                top.destroy()
                self.browse_company()
            ttk.Button(buttons, text="Browse…", command=browse).grid(
                row=0, column=0, padx=(0, 6))
            ttk.Button(buttons, text="Close", command=top.destroy).grid(
                row=0, column=1)
            top.protocol("WM_DELETE_WINDOW", top.destroy)
            return top

        ttk.Label(frame, text=FIND_CHOOSE_TEXT, wraplength=620,
                  justify="left").grid(row=0, column=0, sticky="w")
        columns = ("name", "folder", "modified", "size")
        table = ttk.Treeview(frame, columns=columns, show="headings",
                             height=min(max(len(result.found), 3), 10),
                             selectmode="browse")
        for column, title, width in (("name", "File name", 170),
                                     ("folder", "Folder", 280),
                                     ("modified", "Last modified", 120),
                                     ("size", "Size", 70)):
            table.heading(column, text=title)
            table.column(column, width=width, anchor="w",
                         stretch=column == "folder")
        paths_by_row = {}
        for item in result.found:
            row = table.insert("", "end", values=found_row(item))
            paths_by_row[row] = item.path
        table.grid(row=1, column=0, sticky="nsew", pady=(8, 0))
        scroll = ttk.Scrollbar(frame, orient="vertical",
                               command=table.yview)
        table.configure(yscrollcommand=scroll.set)
        scroll.grid(row=1, column=1, sticky="ns", pady=(8, 0))
        frame.rowconfigure(1, weight=1)
        first = table.get_children()[0]
        table.selection_set(first)
        table.focus(first)
        # Keyboard focus on the list, so Return chooses the selected row.
        with contextlib.suppress(Exception):
            top.lift()
            table.focus_set()
        if result.stopped:
            ttk.Label(frame, text=FIND_PARTIAL_TEXT, wraplength=620,
                      justify="left").grid(row=2, column=0, sticky="w",
                                           pady=(6, 0))
        buttons.grid(row=3, column=0, sticky="e", pady=(12, 0))

        def use(_event=None):
            chosen = table.selection()
            if chosen:
                self.company.set(os.path.normpath(paths_by_row[chosen[0]]))
                top.destroy()
        table.bind("<Double-1>", use)
        table.bind("<Return>", use)
        top.table = table
        top.use = use
        def again():
            top.destroy()
            self.find_files(fresh=True)
        top.again = again
        ttk.Button(buttons, text=FIND_AGAIN_TEXT, command=again).grid(
            row=0, column=0, padx=(0, 18))
        ttk.Button(buttons, text="Use this file", command=use).grid(
            row=0, column=1, padx=(0, 6))
        ttk.Button(buttons, text="Cancel", command=top.destroy).grid(
            row=0, column=2)
        top.protocol("WM_DELETE_WINDOW", top.destroy)
        return top

    def browse_output(self):
        from tkinter import filedialog
        path = filedialog.askdirectory(
            parent=self.root, title="Choose a new or empty folder",
            mustexist=False)
        if path:
            self.output.set(os.path.normpath(path))

    def toggle_details(self):
        self.details_shown = not self.details_shown
        if self.details_shown:
            self.log_frame.grid(row=8, column=0, sticky="nsew", pady=(4, 0))
            self.outer.rowconfigure(8, weight=1)
            self.details_button.configure(text="Hide details ▾")
        else:
            self.log_frame.grid_remove()
            self.outer.rowconfigure(8, weight=0)
            self.details_button.configure(text="Show details ▸")

    def copy_log(self):
        self.root.clipboard_clear()
        self.root.clipboard_append(self.log_text())
        self.progress_detail.set("The log was copied to the clipboard.")

    def run_check(self):
        from ledgerferry import checks
        company = self.company.get().strip() or None
        output = self.output.get().strip() or None
        self._clear_result()
        self.progress.set("Checking…")
        self.append("== Check")
        self.set_busy(True)

        def work():
            try:
                results = checks.run_checks(company, output_folder=output)
            except Exception as exc:  # shown, never a traceback in a window
                self.queue.put(("check-error", "%s: %s"
                                % (type(exc).__name__, exc)))
                return
            self.queue.put(("check", results))

        threading.Thread(target=work, daemon=True).start()

    def start(self):
        from tkinter import messagebox
        kind, folder = plan_output(self.output.get(), self.stamped_output,
                                   self.used_folders)
        if kind == "fresh":
            self.stamped_output = default_output_folder(folder)
            self.output.set(self.stamped_output)
            folder = self.stamped_output
        elif kind == "resume":
            if self.ask_choice(
                    APP_TITLE,
                    "This folder holds a run that was stopped before it "
                    "finished:\n%s\n\nResume it from where it stopped?\n\nTo "
                    "start a new run instead, choose a new or empty folder "
                    "(or clear the Where to save field)." % folder,
                    "Resume this run", "Cancel"):
                self.continue_run(folder)
            return
        elif kind == "root":
            messagebox.showinfo(
                APP_TITLE,
                "That folder already holds a finished LedgerFerry "
                "extract:\n%s\n\nA new run is never saved inside another "
                "one. Choose a new or empty folder, or clear the Where to "
                "save field to get a new dated folder." % folder,
                parent=self.root)
            return
        elif kind == "not-empty":
            if not messagebox.askyesno(
                    APP_TITLE,
                    "The folder\n%s\nalready has files in it. LedgerFerry "
                    "saves into a new, empty folder so nothing gets mixed "
                    "up.\n\nSave into a new dated folder inside it instead?"
                    % folder, parent=self.root):
                return
            self.stamped_output = default_output_folder(folder)
            self.output.set(self.stamped_output)
            folder = self.stamped_output
        problem = start_problem(self.company.get(), folder)
        if problem:
            messagebox.showinfo(APP_TITLE, problem, parent=self.root)
            return
        company = self.company.get().strip()
        if needs_first_run_prompt(self.connected_before(company),
                                  quickbooks_running()):
            if not self.ask_choice(
                    "%s — %s" % (APP_TITLE, HELP_TITLE), FIRST_RUN_QUESTION,
                    "I opened it — start now", "Cancel"):
                return
        # Absolute here: the child runs in the home folder (`child_cwd`),
        # where a relative folder would mean something else.
        folder = os.path.abspath(folder)
        self.settings["company_file"] = company
        self.settings["output_parent"] = os.path.dirname(folder)
        self._save_settings()
        self.launch(extract_args(company, folder, self.auto_recover.get()),
                    folder, company)

    def resume(self):
        from tkinter import filedialog
        from ledgerferry import paths
        parent = self._output_parent() or paths.default_extract_parent()
        path = filedialog.askdirectory(
            parent=self.root,
            title="Choose the folder of the run to continue",
            initialdir=parent if os.path.isdir(parent) else None,
            mustexist=True)
        if not path:
            return
        self.continue_run(os.path.normpath(path))

    def continue_run(self, folder=None):
        """Resume `folder` (default: the last run's). The output field is
        left alone: the next Start still gets a new folder."""
        folder = folder or self.last_folder
        if not folder:
            return
        company = None
        with contextlib.suppress(Exception):
            # The file the root was read from, for the "connected before"
            # fact (read only through extract's spelling check).
            from ledgerferry import extract
            company = extract.recorded_company_file(folder)
        self.launch(resume_args(folder, self.auto_recover.get()), folder,
                    company)

    def stop(self):
        from tkinter import messagebox
        if not child_running(self.child):
            return
        if not messagebox.askyesno(
                APP_TITLE, stop_question(self.last_folder), parent=self.root):
            return
        if not child_running(self.child):
            return  # it ended while the dialog was open: its banner stands
        self.stopped = True
        self.append("== Stopping…")
        child = self.child
        if ask_child_to_stop(child):
            self.progress.set("Stopping — finishing the current request "
                              "and closing the QuickBooks session…")
            self.root.after(STOP_GRACE_MS, self._force_stop, child)

    def _force_stop(self, child):
        if child_running(child):
            self.append("== The run did not stop in time; ending it.")
            with contextlib.suppress(OSError):
                child.terminate()

    def _open_folder(self, folder):
        while folder and not os.path.isdir(folder):
            parent = os.path.dirname(folder)
            if parent == folder:
                break
            folder = parent
        if folder and os.path.isdir(folder):
            os.startfile(folder)  # noqa: S606 -- opens Explorer on a folder
        else:
            self.append("The output folder does not exist yet.")

    def open_output(self):
        self._open_folder(self.last_folder or self.output.get().strip())

    def open_csv(self):
        folder = self.last_folder or ""
        csv_dir = os.path.join(folder, "csv")
        self._open_folder(csv_dir if os.path.isdir(csv_dir) else folder)

    def close(self):
        from tkinter import messagebox
        if child_running(self.child):
            if not messagebox.askyesno(
                    APP_TITLE, close_question(self.last_folder),
                    parent=self.root):
                return
            self.stopped = True
            self.closing = True
            child = self.child
            if ask_child_to_stop(child):
                self.progress.set("Stopping — the window closes when the "
                                  "run has stopped…")
                self.root.after(STOP_GRACE_MS, self._force_stop, child)
                return
        self.root.destroy()

    # -- the manual-exports checklist ---------------------------------------
    def _checklist_offer(self, folder, manifest):
        """After a finished run: the checklist's button (True when it is
        offered). Its count and the summary's line follow from a scan on a
        worker thread (a resumed root may already hold large workbooks), which
        comes back through the queue as a "checklist" message."""
        from ledgerferry import manualexports
        if manualexports.extract_folder_problem(folder):
            return False
        self.checklist_changed(folder, [])

        def work():
            try:
                statuses = manualexports.checklist(folder, manifest=manifest)
            except Exception:  # noqa: BLE001 -- the button still opens it
                return
            self.queue.put(("checklist", (folder, statuses)))

        threading.Thread(target=work, daemon=True).start()
        return True

    def checklist_changed(self, folder, statuses):
        """The checklist of `folder` changed: the end summary's line and
        the result button follow it when it is this window's last run."""
        from ledgerferry import manualexports
        if not folder or not self.last_folder or \
                _key(folder) != _key(self.last_folder):
            return
        self.checklist_button.configure(text=checklist_button_text(statuses))
        if self.summary_lines and statuses:
            lines = [line for line in self.summary_lines
                     if not line.startswith("Manual exports:")]
            lines.append(manualexports.summary_line(statuses))
            self.summary_lines = lines
            self.summary.set("\n".join(lines))

    def show_checklist(self, folder, opener=None):
        """Open the checklist of `folder` (a finished extract), or bring
        its open window to the front."""
        from tkinter import messagebox
        from ledgerferry import manualexports
        if not folder:
            return None
        problem = manualexports.extract_folder_problem(folder)
        if problem:
            messagebox.showinfo(APP_TITLE, problem, parent=self.root)
            return None
        window = self.checklist_window
        if window is not None and not window.closed:
            with contextlib.suppress(Exception):
                if window.top.winfo_exists() and \
                        _key(window.root_folder) == _key(folder):
                    window.top.deiconify()
                    window.top.lift()
                    return window
            window.close()
        self.checklist_window = ChecklistWindow(self, folder, opener=opener)
        return self.checklist_window

    def choose_checklist(self):
        """The main window's checklist button: choose a finished extract
        folder, then open its checklist."""
        from tkinter import filedialog
        from ledgerferry import paths
        if self.last_folder and os.path.isdir(self.last_folder):
            start = self.last_folder
        else:
            start = self._output_parent() or paths.default_extract_parent()
        path = filedialog.askdirectory(
            parent=self.root, title=CHECKLIST_PICK_TITLE,
            initialdir=start if os.path.isdir(start) else None,
            mustexist=True)
        if path:
            self.show_checklist(os.path.normpath(path))

    # -- the child process --------------------------------------------------
    def _clear_result(self):
        self.banner.set("")
        self.summary.set("")
        self.summary_lines = []
        self.progress_detail.set("")
        self._show_result_buttons(open_folder=has_content(self.last_folder))

    def launch(self, args, folder, company):
        command = child_command(args)
        self._clear_result()
        self.stopped = False
        self.csv_written = False
        self.last_folder = folder
        self.run_company = company
        self.progress_state = RunProgress()
        # Where this run's part of the log starts: only that part is saved
        # into its folder.
        self.log_mark = self.log.index("end-1c")
        self.append("== ledgerferry " + " ".join(args))
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            self.child = subprocess.Popen(
                command, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT, env=child_env(),
                cwd=child_cwd(), creationflags=flags)
        except OSError as exc:
            self.child = None
            self.append("Could not start %s (%s)." % (command[0], exc))
            self.banner.set("LedgerFerry could not be started — see "
                            "Details.")
            return
        self.run_started = time.monotonic()
        self.progress.set(step_text(None))
        self.progress_detail.set(self.progress_state.detail_text(0))
        self.set_busy(True)
        child = self.child
        threading.Thread(target=self._read, args=(child,),
                         daemon=True).start()

    def _read(self, child):
        """Reader thread: lines to the queue, then the exit code."""
        for raw in iter(child.stdout.readline, b""):
            self.queue.put(("line", raw.decode("utf-8", errors="replace")))
        child.stdout.close()
        self.queue.put(("exit", child.wait()))

    def _finished(self, code):
        child, self.child = self.child, None
        with contextlib.suppress(Exception):
            child.stdin.close()
        self.set_busy(False)
        folder = self.last_folder
        state = self.progress_state
        self.append("== The run ended (exit code %s)." % code)
        if state.connected or code in (0, 1):
            if self.run_company:
                self.remember_connected(self.run_company)
        manifest = read_manifest(folder)
        code, stopped = settle_stop(code, self.stopped, manifest,
                                    self.csv_written)
        if code not in (0, 1):
            manifest = None
        if has_content(folder) and folder not in self.used_folders:
            # Only a folder the run wrote into is "used": one it was
            # refused on (nothing created) stays the user's choice.
            self.used_folders.append(folder)
        csv_dir = os.path.join(folder, "csv")
        has_csv = self.csv_written and os.path.isdir(csv_dir)
        resumable = (stopped or code == 2) and is_resumable(folder)
        self.banner.set(outcome_banner(code, manifest, stopped,
                                       self.csv_written, resumable))
        if stopped:
            self.progress.set("Stopped.")
        elif code in (0, 1):
            self.progress.set("Finished.")
        else:
            self.progress.set("The run ended.")
        elapsed = time.monotonic() - (self.run_started or time.monotonic())
        detail = "Took %s." % format_elapsed(elapsed)
        if state.crashes:
            detail += (" QuickBooks crashed %d time%s; LedgerFerry restarted "
                       "it each time." % (state.crashes,
                                          "" if state.crashes == 1 else "s"))
        if state.leftover_box:
            detail += "\n" + LEFTOVER_BOX_TEXT
        self.progress_detail.set(detail)
        first_run_steps = False
        checklist = False
        if stopped or (resumable and code not in (0, 1)):
            # A stopped run's manifest (if any) describes a partial read:
            # no "records copied" summary for it.
            if resumable:
                self.summary.set("What was copied so far is kept in %s."
                                 % folder)
        elif code in (0, 1):
            problems = (needs_a_look(manifest, self.csv_written)
                        if code == 1 else ())
            self.summary_lines = run_summary(
                manifest, folder, csv_dir if has_csv else None, problems)
            self.summary.set("\n".join(self.summary_lines))
            checklist = self._checklist_offer(folder, manifest)
        elif code == 6:
            if self.run_company and self.connected_before(self.run_company):
                self.summary.set(NOT_REACHED_TEXT)
            else:
                first_run_steps = True
                self.summary.set("On the first run on this PC, QuickBooks "
                                 "must be open so you can allow "
                                 "LedgerFerry:\n"
                                 + "\n".join(HELP_STEPS[1:8]))
        self._show_result_buttons(csv=has_csv and not stopped,
                                  open_folder=has_content(folder),
                                  steps=first_run_steps, resume=resumable,
                                  checklist=checklist)
        saved = save_window_log(folder, self.log_text(self.log_mark))
        if saved:
            self.append("== This log was saved to %s" % saved)
        if self.closing:
            self.root.destroy()

    def poll(self):
        """Drain the queue on the tk thread."""
        try:
            while True:
                kind, value = self.queue.get_nowait()
                if kind == "line":
                    self.append(value)
                    if wrote_csv(value):
                        self.csv_written = True
                    if self.progress_state.feed(value) and not self.stopped:
                        self.progress.set(step_text(self.progress_state.step))
                elif kind == "exit":
                    self._finished(value)
                    if self.closing:
                        return
                elif kind == "check":
                    from ledgerferry import checks
                    for result in value:
                        self.append(checks.format_line(result))
                    self.set_busy(False)
                    self.progress.set("Check finished.")
                    self.banner.set(check_banner(value))
                    if any(result.status != checks.OK for result in value):
                        self._show_details(True)
                elif kind == "found":
                    self._found_done(*value)
                elif kind == "checklist":
                    self.checklist_changed(*value)
                elif kind == "check-error":
                    self.append("The check itself failed: %s" % value)
                    self.set_busy(False)
                    self.progress.set("Check finished.")
                    self.banner.set(CHECK_ERROR_BANNER)
        except queue.Empty:
            pass
        if self.busy and self.child and self.run_started is not None:
            self.progress_detail.set(self.progress_state.detail_text(
                time.monotonic() - self.run_started))
        with contextlib.suppress(Exception):
            self.root.after(POLL_MS, self.poll)

    def _show_details(self, shown):
        if shown != self.details_shown:
            self.toggle_details()


class ChecklistWindow:
    """The manual-exports checklist of one finished extract (not modal).

    The folder is scanned on a worker thread every `CHECKLIST_SCAN_MS`
    (metadata, then only the matching files that changed: see
    `manualexports.Scanner`), so a large workbook being checked never
    freezes the window; the results come back through a queue drained with
    `after()`, like the main window's. The marks are written to
    `manual-exports\\checklist.json` as they are made.
    """

    def __init__(self, app, root_folder, opener=None,
                 scan_ms=CHECKLIST_SCAN_MS):
        from tkinter import ttk
        from ledgerferry import manualexports
        tk = app.tk
        self.app = app
        self.me = manualexports
        self.root_folder = root_folder
        self.opener = opener or os.startfile
        self.scan_ms = scan_ms
        self.items = manualexports.load_items()
        self.scanner = manualexports.Scanner(self.items)
        self.state = manualexports.load_state(root_folder)
        self.manifest = manualexports.read_manifest(root_folder)
        self.verdicts = None
        self.statuses = []
        self.results = queue.Queue()
        self.scanning = False
        self.closed = False
        self.after_ids = {}

        top = tk.Toplevel(app.root)
        top.title("%s — %s" % (APP_TITLE, CHECKLIST_TITLE))
        top.transient(app.root)
        top.minsize(560, 480)
        self.top = top
        frame = ttk.Frame(top, padding=14)
        frame.grid(row=0, column=0, sticky="nsew")
        top.columnconfigure(0, weight=1)
        top.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        ttk.Label(frame, text=CHECKLIST_TITLE, font=app.bold).grid(
            row=0, column=0, sticky="w")
        ttk.Label(frame, text=CHECKLIST_INTRO, wraplength=640,
                  justify="left").grid(row=1, column=0, sticky="w",
                                       pady=(4, 0))
        ttk.Label(frame, text="Folder: " + manualexports.folder_of(
            root_folder), wraplength=640, foreground="gray30").grid(
            row=2, column=0, sticky="w", pady=(4, 0))
        self.progress = tk.StringVar(value="Looking at the folder…")
        ttk.Label(frame, textvariable=self.progress, font=app.bold).grid(
            row=3, column=0, sticky="w", pady=(8, 2))

        table = ttk.Treeview(frame, columns=("item", "status"),
                             show="headings", height=len(self.items),
                             selectmode="browse")
        table.heading("item", text="What to export")
        table.heading("status", text="Status")
        table.column("item", width=420, anchor="w", stretch=True)
        table.column("status", width=130, anchor="w", stretch=False)
        self.rows = {}
        for item in self.items:
            row = table.insert("", "end", values=(
                "%d. %s" % (item.number, item.title), "…"))
            self.rows[row] = item.id
        table.grid(row=4, column=0, sticky="ew")
        table.bind("<<TreeviewSelect>>", lambda _e: self._show_selected())
        self.table = table

        detail_frame = ttk.Frame(frame)
        detail_frame.grid(row=5, column=0, sticky="nsew", pady=(8, 0))
        detail_frame.columnconfigure(0, weight=1)
        detail_frame.rowconfigure(0, weight=1)
        frame.rowconfigure(5, weight=1)
        self.detail = tk.Text(detail_frame, height=14, wrap="word",
                              state="disabled")
        scroll = ttk.Scrollbar(detail_frame, orient="vertical",
                               command=self.detail.yview)
        self.detail.configure(yscrollcommand=scroll.set)
        self.detail.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")

        self.note = tk.StringVar(value="")
        ttk.Label(frame, textvariable=self.note, foreground="firebrick",
                  wraplength=640).grid(row=6, column=0, sticky="w",
                                       pady=(4, 0))
        buttons = ttk.Frame(frame)
        buttons.grid(row=7, column=0, sticky="ew", pady=(8, 0))
        buttons.columnconfigure(3, weight=1)
        self.open_button = ttk.Button(buttons, text="Open the folder",
                                      command=self.open_folder)
        self.mark_button = ttk.Button(buttons,
                                      text="Mark as not needed / empty…",
                                      command=self.ask_mark)
        self.undo_button = ttk.Button(buttons, text="Undo",
                                      command=self.undo)
        for column, button in enumerate((self.open_button, self.mark_button,
                                         self.undo_button)):
            button.grid(row=0, column=column, padx=(0, 6))
        ttk.Button(buttons, text="Close", command=self.close).grid(
            row=0, column=4, sticky="e")
        top.protocol("WM_DELETE_WINDOW", self.close)

        first = table.get_children()[0]
        table.selection_set(first)
        table.focus(first)
        self._update_buttons()
        self._scan()
        self._later("poll", POLL_MS, self._poll)

    # -- scanning -----------------------------------------------------------
    def _later(self, name, delay, callback):
        """Schedule `callback`; one pending call per name, so close()
        cancels everything still waiting."""
        if not self.closed:
            self.after_ids[name] = self.top.after(delay, callback)

    def _scan(self):
        """Start one scan on a worker thread, unless one is running."""
        if self.closed or self.scanning:
            return
        self.scanning = True
        folder = self.me.folder_of(self.root_folder)

        def work():
            try:
                verdicts = self.scanner.scan(folder)
            except Exception:  # noqa: BLE001 -- the next scan tries again
                verdicts = None
            self.results.put(verdicts)

        threading.Thread(target=work, daemon=True).start()

    def _poll(self):
        if self.closed:
            return
        try:
            while True:
                verdicts = self.results.get_nowait()
                self.scanning = False
                if verdicts is not None:
                    self.verdicts = verdicts
                    self._recompute()
                self._later("scan", self.scan_ms, self._scan)
        except queue.Empty:
            pass
        self._later("poll", POLL_MS, self._poll)

    def _recompute(self):
        """The statuses from the last scan and the current marks, shown."""
        if self.verdicts is None:
            return
        self.statuses = self.me.statuses_from(self.items, self.verdicts,
                                              self.state, self.manifest)
        by_id = {status.item.id: status for status in self.statuses}
        for row, item_id in self.rows.items():
            self.table.item(row, values=checklist_row(by_id[item_id]))
        self.progress.set(self.me.progress_text(self.statuses))
        self._show_selected()
        self.app.checklist_changed(self.root_folder, self.statuses)

    # -- the selected item --------------------------------------------------
    def selected(self):
        """The selected item's ItemStatus, or None (before the first
        scan)."""
        chosen = self.table.selection()
        if not chosen:
            return None
        item_id = self.rows.get(chosen[0])
        for status in self.statuses:
            if status.item.id == item_id:
                return status
        return None

    def _show_selected(self):
        status = self.selected()
        if status is not None:
            text = checklist_detail(status)
        else:
            chosen = self.table.selection()
            item_id = self.rows.get(chosen[0]) if chosen else None
            item = next((item for item in self.items
                         if item.id == item_id), None)
            text = self.me.describe(item) if item else ""
        self.detail.configure(state="normal")
        self.detail.delete("1.0", "end")
        self.detail.insert("1.0", text)
        self.detail.configure(state="disabled")
        self._update_buttons()

    def _update_buttons(self):
        status = self.selected()
        marked = status is not None and status.status == self.me.NOT_NEEDED \
            and not status.auto
        can_mark = status is not None and status.status not in (
            self.me.DONE, self.me.NOT_NEEDED)
        self.mark_button.configure(state="normal" if can_mark else "disabled")
        self.undo_button.configure(state="normal" if marked else "disabled")

    # -- the buttons --------------------------------------------------------
    def open_folder(self):
        """Create `manual-exports\\` when missing (it inherits the extract
        folder's owner-only permissions; nothing is loosened) and open it."""
        try:
            folder = self.me.ensure_folder(self.root_folder)
        except (OSError, ValueError) as exc:
            self.note.set("The folder could not be made (%s)."
                          % type(exc).__name__)
            return None
        if self.me.acl_inherited(folder) is False:
            self.note.set(CHECKLIST_ACL_NOTE)
        with contextlib.suppress(OSError):
            self.opener(folder)
        self._scan()
        return folder

    def ask_mark(self):
        from tkinter import simpledialog
        status = self.selected()
        if status is None:
            return
        note = simpledialog.askstring(
            CHECKLIST_TITLE, CHECKLIST_NOTE_PROMPT, parent=self.top)
        if note is None:
            return
        self.mark(status.item.id, note)

    def mark(self, item_id, note=""):
        self._save(self.me.mark_not_needed(self.state, item_id, note))

    def undo(self, item_id=None):
        if item_id is None:
            status = self.selected()
            if status is None:
                return
            item_id = status.item.id
        self._save(self.me.undo_mark(self.state, item_id))

    def _save(self, state):
        try:
            self.me.save_state(self.root_folder, state)
        except (OSError, ValueError) as exc:
            self.note.set("Your change could not be saved (%s)."
                          % type(exc).__name__)
            return
        self.state = state
        self.note.set("")
        self._recompute()

    def close(self):
        self.closed = True
        for after_id in self.after_ids.values():
            with contextlib.suppress(Exception):
                self.top.after_cancel(after_id)
        self.after_ids = {}
        with contextlib.suppress(Exception):
            self.top.destroy()


def stop_question(folder):
    """The Stop confirmation, naming the run's folder."""
    where = ("\n\nWhat was copied so far stays in\n%s" % folder) if folder \
        else "\n\nWhat was copied so far stays in the output folder."
    return ("Stop the run now?" + where + "\n\nResume this run (or "
            "Resume a stopped run… with that folder) picks it up later "
            "from where it stopped.")


def close_question(folder):
    """The close-while-running confirmation, naming the run's folder."""
    where = (" in\n%s" % folder) if folder else " in the output folder"
    return ("A run is still going. Stop it and close?\n\nWhat was copied so "
            "far stays" + where + ".\nResume a stopped run… with that "
            "folder picks it up later.")


def build(root=None, **kwargs):
    import tkinter as tk
    root = root or tk.Tk()
    return root, App(root, **kwargs)


def main():
    root, _app = build()
    root.mainloop()
    return 0


def _smoke_checklist(app, root):
    """The checklist window on a throwaway extract folder (a manifest that
    says it finished, nothing else): its first scan, a mark and its undo,
    Open the folder (without opening Explorer), then closed and removed."""
    import shutil
    import tempfile
    from ledgerferry import manualexports
    folder = tempfile.mkdtemp(prefix="ledgerferry-smoke-")
    try:
        with open(os.path.join(folder, "manifest.json"), "w",
                  encoding="utf-8") as handle:
            json.dump({"finished_at": "2026-01-01T00:00:00"}, handle)
        opened = []
        window = app.show_checklist(folder, opener=opened.append)
        if window is None:
            raise RuntimeError("the checklist did not open")
        for _ in range(300):
            root.update()
            if window.statuses:
                break
            time.sleep(0.01)
        if len(window.statuses) != len(window.items) or not window.items:
            raise RuntimeError("the checklist's first scan did not finish")
        if window.progress.get() != manualexports.progress_text(
                window.statuses):
            raise RuntimeError("the checklist shows no progress line")
        item_id = window.items[1].id
        window.mark(item_id, "smoke test")
        if window.statuses[1].status != manualexports.NOT_NEEDED:
            raise RuntimeError("Mark as not needed did not take")
        window.undo(item_id)
        if window.statuses[1].status == manualexports.NOT_NEEDED:
            raise RuntimeError("Undo did not take")
        if window.open_folder() is None or not opened:
            raise RuntimeError("Open the folder did not make the folder")
        root.update()
        window.close()
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def smoke_test(pump=20):
    """Build the window, open the Help dialog, a two-button dialog, the
    Details pane, both company-file chooser dialogs and the manual-exports
    checklist (on a throwaway folder), pump the events briefly, destroy it
    all; 0 on success. Starts no child process, runs no check, reads and
    writes no settings, and searches no real folder (the company-file search
    runs once over an empty folder list)."""
    root, app = build(settings_file="", persist=False, auto_find=False)
    try:
        for widget in (app.find_button, app.find_note_label,
                       app.company_hint):
            if not widget.winfo_exists():
                raise RuntimeError("a company-file widget is missing")
        if "Find my company files" not in app.company_hint.cget("text"):
            raise RuntimeError("the company-file hint lost the button name")
        sample = findfiles.SearchResult(
            [findfiles.Found("C:/x/Co.QBW", "Co.QBW", "C:/x",
                             1_700_000_000, 5_000_000)],
            findfiles.STOPPED_TIME)
        chooser = app._found_window(sample)
        chooser.update_idletasks()
        chooser.use()
        if app.company.get() != os.path.normpath("C:/x/Co.QBW"):
            raise RuntimeError("Use this file did not fill the field")
        empty = app._found_window(findfiles.SearchResult([], None))
        app.find_files(roots=[])
        for _ in range(300):
            root.update()
            if not app.finding:
                break
            time.sleep(0.01)
        if app.finding or app.found_window is None:
            raise RuntimeError("the search did not finish")
        # The start-up search found one file: Use it fills the field.
        app.company.set("")
        app._found_done(sample, True, app.find_token)
        if not app.use_found_button.winfo_ismapped() and \
                not app.use_found_button.grid_info():
            raise RuntimeError("Use it is not offered for one file")
        app.use_found_one()
        if app.company.get() != os.path.normpath("C:/x/Co.QBW"):
            raise RuntimeError("Use it did not fill the field")
        # A later click shows the kept result at once (no new search).
        app.find_files()
        if app.finding or app.found_window is None:
            raise RuntimeError("Find did not show the kept result")
        # A search stuck in a slow drive gives the button back.
        app.finding = True
        app.find_token += 1
        app._find_timed_out(app.find_token)
        if app.finding or str(app.find_button.cget("state")) != "normal":
            raise RuntimeError("a stuck search kept the Find button")
        app.toggle_details()
        app.show_help()
        answer = app.tk.BooleanVar(value=False)
        choice = app._choice_window(APP_TITLE, FIRST_RUN_QUESTION,
                                    "I opened it — start now", "Cancel",
                                    answer)
        _smoke_checklist(app, root)
        app._show_result_buttons(csv=True, open_folder=True, steps=True,
                                 resume=True, checklist=True)
        app.progress.set(step_text(2))
        app.progress_detail.set(RunProgress().detail_text(65))
        app.banner.set(BANNERS[6])
        app.summary.set("\n".join(run_summary(None, "C:\\x")))
        app.set_busy(True)
        for _ in range(pump):
            root.update_idletasks()
            root.update()
        app.set_busy(False)
        choice.destroy()
        empty.destroy()
        app.found_window.destroy()
    finally:
        root.destroy()
    return 0
