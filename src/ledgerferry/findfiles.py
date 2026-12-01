"""Find QuickBooks company files (`*.qbw`) for the window's "Find my company
files" button.

Pure standard library and file *metadata* only: it lists folders and reads
each match's name, size and modified time. It never opens a company file,
never talks to QuickBooks and never follows a junction or symlink. The
window runs it on a worker thread; the root list, the clock and the limits
are arguments, so it is tested on temporary folders without a display.
"""

import collections
import os
import stat
import time

# The company-file extension, matched in any case. It is an argument of the
# search so that tests can look for a harmless extension: QuickBooks' file
# monitor service reacts to every new `.QBW` on disk (see tests/test_spike.py).
COMPANY_EXTENSION = ".qbw"

# Where QuickBooks Desktop puts company files by default.
QB_DEFAULT_SUBPATH = os.path.join("Documents", "Intuit", "QuickBooks")
DEFAULT_PUBLIC = "C:\\Users\\Public"

# About 20 seconds and 200 hits: a search must never turn into a long scan
# of a whole disk, and a list longer than that is not a list a person reads.
TIME_LIMIT_SECONDS = 20.0
MAX_RESULTS = 200

# A folder with this name is never searched (settings and caches of apps,
# never where a person keeps a company file).
SKIP_NAMES = frozenset({"appdata"})

_HIDDEN = getattr(stat, "FILE_ATTRIBUTE_HIDDEN", 0x2)
_SYSTEM = getattr(stat, "FILE_ATTRIBUTE_SYSTEM", 0x4)
_REPARSE = getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x400)

# Why a search ended before it had looked everywhere.
STOPPED_TIME = "time"
STOPPED_CAP = "cap"

Found = collections.namedtuple("Found", "path name folder modified size")
SearchResult = collections.namedtuple("SearchResult", "found stopped")


def is_company_file(name, extension=COMPANY_EXTENSION):
    """True for exactly the `.qbw` extension, any case (`.QBW.TLG`,
    `.QBW.ND` and a bare `.qbw` with no name are not company files)."""
    stem, ext = os.path.splitext(name)
    return bool(stem) and ext.lower() == extension.lower()


def qb_default_folder(environ=None):
    """QuickBooks' default company folder (it may not exist)."""
    environ = os.environ if environ is None else environ
    public = environ.get("PUBLIC") or DEFAULT_PUBLIC
    return os.path.join(public, QB_DEFAULT_SUBPATH)


def is_local_path(path, drive_type=None):
    """False for a UNC path or a drive Windows reports as a network drive.
    `drive_type` is injectable (a function from a drive root such as `Z:\\`
    to the Win32 drive type); the default asks Windows and is unknown
    (treated as local) anywhere else or on any error."""
    normal = os.path.normpath(path)
    if normal.startswith("\\\\") or normal.startswith("//"):
        return False
    drive = os.path.splitdrive(normal)[0]
    if not drive:
        return True
    if drive_type is None:
        drive_type = _win_drive_type
    try:
        return drive_type(drive + "\\") != 4        # DRIVE_REMOTE
    except Exception:
        return True


def _win_drive_type(root):
    import ctypes
    return ctypes.windll.kernel32.GetDriveTypeW(root)


def search_roots(remembered_company="", environ=None, profile=None,
                 is_dir=os.path.isdir, drive_type=None):
    """The folders to search, in order, as a list: QuickBooks' default
    company folder, the folder of the remembered company file, then the
    user's profile. Only existing, local folders."""
    environ = os.environ if environ is None else environ
    if profile is None:
        profile = (environ.get("USERPROFILE")
                   or os.path.expanduser("~"))
    candidates = [qb_default_folder(environ)]
    remembered = (remembered_company or "").strip()
    if remembered:
        candidates.append(os.path.dirname(remembered))
    candidates.append(profile)
    roots, seen = [], set()
    for path in candidates:
        if not path:
            continue
        key = os.path.normcase(os.path.abspath(path))
        if key in seen or not is_local_path(path, drive_type):
            continue
        seen.add(key)
        if is_dir(path):
            roots.append(path)
    return roots


def _skip_dir(entry, exclude):
    """True for a folder the search must not enter: AppData, hidden or
    system folders, junctions and symlinks (reparse points), and the
    excluded folders."""
    if entry.name.lower() in SKIP_NAMES:
        return True
    try:
        if entry.is_symlink():
            return True
        attributes = getattr(entry.stat(follow_symlinks=False),
                             "st_file_attributes", 0)
    except OSError:
        return True
    if attributes & (_HIDDEN | _SYSTEM | _REPARSE):
        return True
    return os.path.normcase(os.path.abspath(entry.path)) in exclude


def _is_reparse_root(path, lstat=os.lstat):
    """True when a search root is itself a junction or symlink (a reparse
    point): it is never entered, like such a folder met inside a root. A
    root that cannot be read is left to the search, which skips it."""
    try:
        info = lstat(path)
    except OSError:
        return False
    return (stat.S_ISLNK(info.st_mode)
            or bool(getattr(info, "st_file_attributes", 0) & _REPARSE))


def find_company_files(roots, exclude=(), clock=time.monotonic,
                       time_limit=TIME_LIMIT_SECONDS, cap=MAX_RESULTS,
                       scandir=os.scandir, extension=COMPANY_EXTENSION,
                       lstat=os.lstat):
    """Search `roots` (each recursively, shallow folders first) for `.qbw`
    files. Returns a `SearchResult`: `found` is a list of `Found`, newest
    first, without duplicates; `stopped` is `STOPPED_TIME`, `STOPPED_CAP`
    or None when every root was searched.

    Each root gets its share of the time limit (what is left, split evenly
    over the roots still to search), so one large root -- a remembered
    company file at the top of a drive -- cannot use it all and leave the
    profile unsearched; time a root does not need passes on to the next.
    The clock is read once per folder and once per entry. A root that ran
    out of its share makes the result `STOPPED_TIME`, and the next root is
    still searched.

    Never follows a junction or symlink (a root that is one is skipped),
    and skips AppData, hidden and system folders and the `exclude` folders.
    A folder or file that cannot be read is skipped silently."""
    deadline = clock() + time_limit
    skip = {os.path.normcase(os.path.abspath(path)) for path in exclude}
    found, seen, stopped = [], set(), None
    roots = list(roots)
    for index, root in enumerate(roots):
        if stopped == STOPPED_CAP:
            break
        if _is_reparse_root(root, lstat):
            continue
        now = clock()
        if now > deadline:
            stopped = STOPPED_TIME
            break
        share_end = now + (deadline - now) / (len(roots) - index)
        if _search_root(root, share_end, clock, skip, extension, cap, scandir,
                        found, seen):
            stopped = STOPPED_CAP if len(found) >= cap else STOPPED_TIME
    found.sort(key=lambda item: item.modified, reverse=True)
    return SearchResult(found, stopped)


def _search_root(root, share_end, clock, skip, extension, cap, scandir,
                 found, seen):
    """Breadth-first search of one root until `share_end` or the cap,
    appending to `found`. True when it stopped early (time or cap)."""
    pending = collections.deque([root])
    while pending:
        folder = pending.popleft()
        if clock() > share_end:
            return True
        try:
            with scandir(folder) as entries:
                for entry in entries:
                    if clock() > share_end:
                        return True
                    try:
                        if entry.is_symlink():
                            continue
                        if entry.is_dir(follow_symlinks=False):
                            if not _skip_dir(entry, skip):
                                pending.append(entry.path)
                        elif (is_company_file(entry.name, extension)
                              and entry.is_file(follow_symlinks=False)):
                            key = os.path.normcase(os.path.abspath(
                                entry.path))
                            if key in seen:
                                continue
                            info = entry.stat(follow_symlinks=False)
                            seen.add(key)
                            found.append(Found(
                                entry.path, entry.name,
                                os.path.dirname(entry.path),
                                info.st_mtime, info.st_size))
                            if len(found) >= cap:
                                return True
                    except OSError:
                        continue
        except OSError:
            continue
    return False
