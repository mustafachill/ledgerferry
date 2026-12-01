"""The `ledgerferry` command: one entry point over the existing tools.

    ledgerferry                                 open the window
    ledgerferry gui                             open the window
    ledgerferry check [--company-file PATH]     environment check, read-only
    ledgerferry count [spike options]           count records (metadata only)
    ledgerferry extract [extract options]       read every record, then CSV
    ledgerferry reports ROOT [options]          reports + reconciliation, then CSV
    ledgerferry csv ROOT                        CSV files for an extract root
    ledgerferry manual-exports ROOT             the manual-exports checklist

`count`, `extract` and `reports` hand the rest of the command line to that
tool's own `main()`, so the options, the output and the exit codes are
exactly the tool's. After `extract`/`reports` the CSV export runs on the
root (unless `--no-csv`, which is removed before the tool sees the line).

Every command runs inside one guard: a `ValueError` that escapes is one
`ledgerferry: <message>` line and exit 2 (a JSON or Unicode error is exit 1,
"error while running"), any other exception one line and exit 1;
`LEDGERFERRY_DEBUG=1` lets it through with its traceback. Before any of it,
`configure_stdio` makes a redirected stdout/stderr UTF-8.
"""

import argparse
import contextlib
import json
import os
import sys

from ledgerferry import __version__

USAGE = """usage: ledgerferry [<command> [options]]

With no command, LedgerFerry opens its window.

commands:
  gui              open the window
  check            check that this PC is ready (Windows, 64-bit, QuickBooks
                   SDK, QuickBooks service, QuickBooks process); opens no
                   company file. --company-file PATH also checks that file
  count            count the records per type (metadata only); a saved count
                   serves narrowed runs, --dry-run and --spike; a full
                   extract always counts fresh
  extract          read every record of the company file, read-only, then
                   write the CSV files (--no-csv skips them)
  reports ROOT     run the report queries and the reconciliation against an
                   existing extract root (same as extract --reports-only ROOT),
                   then write the CSV files (--no-csv skips them)
  csv ROOT         write the CSV files of an extract root under ROOT\\csv
  manual-exports ROOT
                   the checklist of what to export by hand from QuickBooks
                   (what its SDK cannot give) into ROOT\\manual-exports: one
                   line per item, To do / Done / Not needed / Check the file.
                   Exit 0 when every item is Done or Not needed, else 1

exit codes:
  0  everything was read and verified (check: the PC is ready)
  1  finished, but something did not match or could not be read
  2  the options were not accepted, or the run was stopped (Ctrl+C, or
     Stop in the window); extract --resume continues a stopped extract
  3  stopped by the read-only safety check; nothing was read
  4  the environment is not ready (QuickBooks, its service or this PC)
  5  that folder or company file cannot be used
  6  extract or reports could not open a session with QuickBooks; nothing
     was read. On the first run on a PC, open QuickBooks with the company
     file as Admin and allow LedgerFerry in QuickBooks' permission dialog

Run `ledgerferry <command> --help` for that command's options.
Set LEDGERFERRY_DEBUG=1 to see the full details of an unexpected error.
"""

NO_CSV = "--no-csv"
DEBUG_ENV = "LEDGERFERRY_DEBUG"
CSV_SUMMARY = "summary.json"
# Set by the window for its child: the child then reads its stdin (a pipe the
# window holds) and a `stop` line stops the run the way Ctrl+C does -- a
# KeyboardInterrupt in the main thread, so every `finally` runs, the
# QuickBooks session is ended and the connection closed. The window falls
# back to terminating the child when it does not end in time (a COM call in
# progress only returns to Python when QuickBooks answers).
STOP_ENV = "LEDGERFERRY_STOP_ON_STDIN"
STOP_LINE = "stop"
STOPPED = 2


@contextlib.contextmanager
def _prog(name):
    """`sys.argv[0]` set to `name` while a tool builds its parser, so its
    usage and error lines say `ledgerferry extract`, not `__main__.py`
    (argparse takes `prog` from the basename of `sys.argv[0]`)."""
    saved = sys.argv[:]
    if sys.argv:
        sys.argv[0] = name
    else:
        sys.argv.append(name)
    try:
        yield
    finally:
        sys.argv[:] = saved


# ---------------------------------------------------------------------------
# CSV after extract / reports
# ---------------------------------------------------------------------------

def export_csv(root):
    """Write the CSV files of `root` and `<root>/csv/summary.json`.

    Returns 0; 2 (with one `ledgerferry:` line on stderr) when the exporter
    refused the root or its input, as `csv_export.main` does; 1 when the
    export or the summary failed otherwise. The CSV exporter's own summary is what is
    written; the manifest is not touched.
    """
    from ledgerferry import csv_export
    try:
        summary = csv_export.export_root(root)
    except csv_export.CsvExportError as exc:
        print("ledgerferry: the CSV export failed: %s" % exc, file=sys.stderr)
        return 2
    except Exception as exc:
        if _debug():
            raise
        print("ledgerferry: the CSV export failed (%s: %s)"
              % (type(exc).__name__, _one_line(exc)), file=sys.stderr)
        return 1
    csv_dir = os.path.join(summary["root"], csv_export.CSV_DIR)
    path = os.path.join(csv_dir, CSV_SUMMARY)
    try:
        os.makedirs(csv_dir, exist_ok=True)
        temp = path + ".tmp"
        with open(temp, "w", encoding="utf-8", newline="\n") as handle:
            json.dump(summary, handle, indent=2, ensure_ascii=False)
            handle.write("\n")
        os.replace(temp, path)
    except OSError as exc:
        print("ledgerferry: the CSV files were written, but %s could not be "
              "(%s)" % (path, type(exc).__name__), file=sys.stderr)
        return 1
    rows = sum(summary["files"].values())
    print("csv: %d files, %d rows under %s" % (summary["total_files"], rows,
                                              csv_dir))
    for skipped in summary["skipped"]:
        print("csv: skipped %s" % skipped)
    for removed in summary["removed"]:
        print("csv: removed stale %s" % removed)
    return 0


def _new_roots(parent, before):
    """Directories under `parent` that were not in `before` and hold a
    `json/` folder, newest first."""
    try:
        names = os.listdir(parent)
    except OSError:
        return []
    found = []
    for name in names:
        if name in before:
            continue
        path = os.path.join(parent, name)
        if os.path.isdir(os.path.join(path, "json")):
            with contextlib.suppress(OSError):
                found.append((os.path.getmtime(path), path))
    return [path for _mtime, path in sorted(found, reverse=True)]


def _listing(parent):
    try:
        return set(os.listdir(parent))
    except OSError:
        return set()


def run_with_csv(tool_argv, run, root_of, csv=True):
    """Run `run(tool_argv)`; when it ends 0 or 1, export the CSV of the root.

    `root_of()` answers the root after the run (or None: a dry run, a root
    that cannot be told). A CSV failure never turns the tool's 1 into 0, and
    turns its 0 into 1.
    """
    code = run(tool_argv)
    if not csv or code not in (0, 1):
        return code
    root = root_of()
    if not root or not os.path.isdir(os.path.join(root, "json")):
        return code
    if export_csv(root) != 0:
        if code == 0:
            print("ledgerferry: the extract itself succeeded; only the CSV "
                  "export failed. Run `ledgerferry csv %s` to try it again."
                  % root, file=sys.stderr)
        return 1
    return code


def _strip_no_csv(argv):
    return [arg for arg in argv if arg != NO_CSV], NO_CSV in argv


# ---------------------------------------------------------------------------
# The commands
# ---------------------------------------------------------------------------

def _count(argv):
    from ledgerferry import spike
    with _prog("ledgerferry count"):
        return spike.main(argv)


def _extract_root_after(argv, parent, before):
    """The root an extract run with `argv` wrote, judged after it ended.

    The tool's own parser reads the line, so every spelling it accepts
    (`--out=X`, an abbreviation) is read the same way. Without
    --out/--resume/--reports-only the run made a new root under
    `default_extract_parent()`: the newest directory that appeared there.
    """
    from ledgerferry import extract
    with _prog("ledgerferry extract"):
        args = extract.parse_args(argv)
    if args.dry_run:
        return None
    named = args.reports_only or args.resume or args.out
    if named:
        return os.path.abspath(named)
    roots = _new_roots(parent, before)
    return roots[0] if roots else None


def _extract(argv):
    from ledgerferry import extract, paths
    argv, no_csv = _strip_no_csv(argv)
    parent = paths.default_extract_parent()
    before = _listing(parent)

    def run(tool_argv):
        with _prog("ledgerferry extract"):
            return extract.main(tool_argv)

    return run_with_csv(argv, run,
                        lambda: _extract_root_after(argv, parent, before),
                        csv=not no_csv)


def _reports(argv):
    from ledgerferry import extract
    argv, no_csv = _strip_no_csv(argv)
    if not argv or argv[0].startswith("-"):
        print("usage: ledgerferry reports ROOT [extract options] [--no-csv]",
              file=sys.stderr)
        return 2
    root = argv[0]
    tool_argv = ["--reports-only", root] + list(argv[1:])

    def run(line):
        with _prog("ledgerferry reports"):
            return extract.main(line)

    def root_of():
        # The tool's own parser reads the line, as for extract: a dry run
        # (`reports ROOT --dry-run`) reads nothing, so it gets no CSV either.
        with _prog("ledgerferry reports"):
            args = extract.parse_args(tool_argv)
        return None if args.dry_run else os.path.abspath(root)

    return run_with_csv(tool_argv, run, root_of, csv=not no_csv)


def _csv(argv):
    from ledgerferry import qbxml
    parser = argparse.ArgumentParser(
        prog="ledgerferry csv",
        description="Write the CSV files of an extract root under ROOT\\csv "
                    "and a summary in ROOT\\csv\\summary.json.")
    parser.add_argument("root", metavar="ROOT", help="the extract root")
    args = parser.parse_args(argv)
    # The same spelling rule as every other path flag: a UNC or device
    # spelling is refused before the filesystem is asked about it.
    if not qbxml.is_local_path(args.root):
        print("ledgerferry: %s is not a plain local path (X:\\...); a UNC "
              "share or device path is refused." % args.root,
              file=sys.stderr)
        return 5
    return export_csv(args.root)


def _check(argv):
    from ledgerferry import checks, paths
    parser = argparse.ArgumentParser(
        prog="ledgerferry check",
        description="Check that this PC is ready to read a QuickBooks "
                    "company file. Read-only: it opens no company file and "
                    "sends nothing to QuickBooks. It also warns when the "
                    "default output folder is inside OneDrive (which would "
                    "upload the extract). Exit 0 when ready (OK or "
                    "WARN only), 4 when any check failed.")
    parser.add_argument("--company-file", dest="company_file", metavar="PATH",
                        help="also check this company file (.QBW): a plain "
                             "absolute local path that exists")
    args = parser.parse_args(argv)
    results = checks.run_checks(args.company_file,
                                output_folder=paths.default_extract_parent())
    for result in results:
        print(checks.format_line(result))
    return checks.exit_code(results)


def _manual_exports(argv):
    from ledgerferry import manualexports, qbxml
    parser = argparse.ArgumentParser(
        prog="ledgerferry manual-exports",
        description="Show the checklist of what to export by hand from "
                    "QuickBooks (what its SDK cannot give) for a finished "
                    "extract, one line per item. Reads only the names, sizes "
                    "and kind of the files in ROOT\\manual-exports and "
                    "changes nothing. Exit 0 when every item is Done or Not "
                    "needed, 1 otherwise, 5 when ROOT cannot be used.")
    parser.add_argument("root", metavar="ROOT", help="the extract root")
    args = parser.parse_args(argv)
    # The same spelling rule as every other path flag (`_csv`).
    if not qbxml.is_local_path(args.root):
        print("ledgerferry: %s is not a plain local path (X:\\...); a UNC "
              "share or device path is refused." % args.root,
              file=sys.stderr)
        return 5
    root = os.path.abspath(args.root)
    problem = manualexports.extract_folder_problem(root)
    if problem:
        print("ledgerferry: " + problem, file=sys.stderr)
        return 5
    statuses = manualexports.checklist(root)
    print("Manual exports for %s" % root)
    print("Files go in %s" % manualexports.folder_of(root))
    for status in statuses:
        print(manualexports.format_line(status))
    print(manualexports.summary_line(statuses))
    return 0 if manualexports.all_complete(statuses) else 1


def _gui(argv):
    if argv:
        print("usage: ledgerferry gui", file=sys.stderr)
        return 2
    from ledgerferry import gui
    return gui.main()


COMMANDS = {"gui": _gui, "check": _check, "count": _count,
            "extract": _extract, "reports": _reports, "csv": _csv,
            "manual-exports": _manual_exports}


# ---------------------------------------------------------------------------
# The guard
# ---------------------------------------------------------------------------

def _debug():
    return os.environ.get(DEBUG_ENV, "").strip() not in ("", "0")


def _one_line(exc):
    """An exception's message as one redacted line: quoted spans out (where
    QuickBooks and Python put names, ids and paths), whitespace collapsed,
    cut -- the redaction every stored message goes through."""
    from ledgerferry import qbxml
    return qbxml._message(exc)


def run_guarded(command, argv):
    """Run one command. argparse's exit is returned as a code; an escaping
    exception becomes one line (exit 2 for a ValueError -- except a JSON
    decode error or any Unicode encode/decode error, which is bad data met
    or a path printed mid-run, never the options -- else 1) unless
    LEDGERFERRY_DEBUG is set, which re-raises it."""
    try:
        return command(argv)
    except KeyboardInterrupt:
        # Ctrl+C, or the window's Stop (`watch_for_stop`). The run's own
        # cleanup already ran on the way out (sessions ended, files
        # closed); what was written stays, and --resume continues it.
        if _debug():
            raise
        print("ledgerferry: stopped on request; what was already written is "
              "kept (an extract continues with --resume <folder>)",
              file=sys.stderr)
        return STOPPED
    except SystemExit as exc:
        if exc.code is None:
            return 0
        if isinstance(exc.code, int):
            return exc.code
        raise
    except (json.JSONDecodeError, UnicodeError) as exc:
        # ValueErrors too, but raised by bad data read mid-run or by text
        # that could not be printed, not by the options: a failed run
        # (exit 1), not a usage refusal.
        if _debug():
            raise
        print("ledgerferry: error while running (%s: %s)"
              % (type(exc).__name__, _one_line(exc)), file=sys.stderr)
        print("ledgerferry: run with %s=1 for details" % DEBUG_ENV,
              file=sys.stderr)
        return 1
    except ValueError as exc:
        if _debug():
            raise
        print("ledgerferry: %s" % _one_line(exc), file=sys.stderr)
        return 2
    except Exception as exc:
        if _debug():
            raise
        print("ledgerferry: unexpected error (%s: %s)"
              % (type(exc).__name__, _one_line(exc)), file=sys.stderr)
        print("ledgerferry: run with %s=1 for details" % DEBUG_ENV,
              file=sys.stderr)
        return 1


def configure_stdio(streams=None):
    """Make stdout and stderr able to print any path.

    A stream that is not a console (a file, a pipe: the window reads the
    child through one) is switched to UTF-8 with `backslashreplace` and line
    buffering, so a path outside the Windows code page (`Łódź`) prints
    instead of raising `UnicodeEncodeError` and every line arrives as it is
    printed. `PYTHONIOENCODING`/`PYTHONUNBUFFERED` cannot do this for the
    frozen program: PyInstaller's bootloader runs Python isolated, so it
    ignores them. A console keeps its encoding (Python writes it as UTF-16
    through the console API) and only gets `backslashreplace`. A stream
    without `reconfigure` (None in a windowed program, a test's StringIO) is
    left alone."""
    if streams is None:
        streams = (sys.stdout, sys.stderr)
    for stream in streams:
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            console = stream.isatty()
        except (OSError, ValueError):
            console = False
        try:
            if console:
                reconfigure(errors="backslashreplace")
            else:
                reconfigure(encoding="utf-8", errors="backslashreplace",
                            line_buffering=True)
        except (OSError, ValueError):
            pass   # a closed or detached stream: nothing to make safer


def watch_for_stop(read, interrupt):
    """Read with `read()` (bytes; b"" at end of file) until a `stop` line,
    then call `interrupt()` once; end quietly at end of file or on a read
    error (the window went away: the run goes on, as in a terminal)."""
    pending = b""
    try:
        while True:
            chunk = read()
            if not chunk:
                return False
            pending += chunk
            while b"\n" in pending:
                line, pending = pending.split(b"\n", 1)
                word = line.strip().decode("ascii", "replace").lower()
                if word == STOP_LINE:
                    interrupt()
                    return True
            pending = pending[-64:]
    except (OSError, ValueError):
        return False


def start_stop_watch(environ=None, stdin=None):
    """Start the stop-line reader when the window asked for it (`STOP_ENV`).

    The interrupt is `_thread.interrupt_main(SIGINT)`: the main thread gets
    a KeyboardInterrupt at its next Python instruction, exactly what Ctrl+C
    gives a terminal run. It needs Python's own SIGINT handler, which is
    put back here in case the embedding left another one.

    The reader uses `os.read` on the file descriptor, never `sys.stdin`'s
    buffered reader: a daemon thread blocked inside a BufferedReader holds
    its lock, and the interpreter's shutdown then dies with a fatal error
    (exit 0xC0000005 instead of the run's own code). Returns the thread, or
    None when nothing was started."""
    import _thread
    import signal
    import threading
    environ = os.environ if environ is None else environ
    if environ.get(STOP_ENV, "").strip() in ("", "0"):
        return None
    try:
        fd = (stdin if stdin is not None else sys.stdin).fileno()
    except (AttributeError, OSError, ValueError):
        return None
    if threading.current_thread() is threading.main_thread():
        with contextlib.suppress(ValueError, OSError):
            signal.signal(signal.SIGINT, signal.default_int_handler)
    thread = threading.Thread(
        target=watch_for_stop,
        args=(lambda: os.read(fd, 256),
              lambda: _thread.interrupt_main(signal.SIGINT)),
        name="ledgerferry-stop", daemon=True)
    thread.start()
    return thread


def main(argv=None):
    configure_stdio()
    watch = start_stop_watch()
    try:
        return _dispatch(argv)
    finally:
        if watch is not None:
            # The run is over: a stop line that arrives now must not
            # interrupt the exit (it would replace the run's own code).
            import signal
            with contextlib.suppress(ValueError, OSError):
                signal.signal(signal.SIGINT, signal.SIG_IGN)


def _dispatch(argv):
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv:
        return run_guarded(_gui, [])
    if argv[0] in ("-h", "--help", "help"):
        print(USAGE, end="")
        return 0
    if argv[0] in ("-V", "--version"):
        print("ledgerferry %s" % __version__)
        return 0
    command = COMMANDS.get(argv[0])
    if command is None:
        print("ledgerferry: unknown command %r\n" % argv[0], file=sys.stderr)
        print(USAGE, end="", file=sys.stderr)
        return 2
    return run_guarded(command, argv[1:])


if __name__ == "__main__":
    sys.exit(main())
