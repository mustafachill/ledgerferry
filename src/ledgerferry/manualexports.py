"""The manual-exports checklist: the nine things QuickBooks' SDK cannot
return, which the user exports by hand from QuickBooks into
`<extract>\\manual-exports\\` (`docs/manual-exports.md`).

LedgerFerry never clicks or types into QuickBooks for these: it only guides
(the items, their steps and warnings are data, `data/manual-exports.json`)
and checks what arrives in the folder. A check reads only the files whose
names match an item, and only as far as telling the kind of file (a PDF's
signature, an Excel workbook's parts and its title word); nothing here ever
prints or logs a file's content -- only names, sizes and the verdict.

The window (`gui.ChecklistWindow`) and `ledgerferry manual-exports FOLDER`
both build on `checklist()`. Pure standard library (zipfile, json).
"""

import codecs
import collections
import contextlib
import datetime
import fnmatch
import json
import os
import stat
import time
import zipfile

DATA_FILE = "manual-exports.json"
FOLDER = "manual-exports"
STATE_FILE = "checklist.json"
STATE_VERSION = 1

# A file that changed within this many seconds, and was not seen with the
# same size and time on the previous scan, may still be being written: it is
# judged on a later scan.
STABLE_SECONDS = 5.0
# How much of a workbook's XML is searched for the report's title word, and
# how much of a text file is read: bounded, whatever the file holds.
MAX_XLSX_SCAN_BYTES = 256 * 1024 * 1024
MAX_TEXT_BYTES = 1024 * 1024
CHUNK = 1024 * 1024
ERROR_ACCESS_DENIED = 5
NOTE_LIMIT = 200

TODO, DONE, NOT_NEEDED, CHECK = "todo", "done", "not_needed", "check"
STATUS_TEXT = {TODO: "To do", DONE: "Done", NOT_NEEDED: "Not needed",
               CHECK: "Check the file"}
COMPLETE = frozenset({DONE, NOT_NEEDED})

# A file's verdict: "ok", "bad" (the reason says why) or "busy" (still being
# written or locked: looked at again on the next scan).
OK, BAD, BUSY = "ok", "bad", "busy"

Item = collections.namedtuple(
    "Item", "id number title why where steps warnings files condition "
            "also_named")
FileSpec = collections.namedtuple(
    "FileSpec", "name pattern extensions min recommend title_words kind")
Verdict = collections.namedtuple("Verdict", "state reason size")
ItemStatus = collections.namedtuple(
    "ItemStatus", "item status details note auto")

PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"
PDF_SIGNATURE = b"%PDF-"
XLSX_WORKBOOK = "xl/workbook.xml"
XLSX_SHARED_STRINGS = "xl/sharedStrings.xml"
CONDITIONS = frozenset({"lead_refused"})


# ---------------------------------------------------------------------------
# The items (data)
# ---------------------------------------------------------------------------

def _strings(value, where):
    if not isinstance(value, list) or not all(
            isinstance(text, str) and text for text in value):
        raise ValueError("%s: not a list of texts" % where)
    return tuple(value)


def _spec(data, where):
    if not isinstance(data, dict):
        raise ValueError("%s: not an object" % where)
    name, pattern = data.get("name"), data.get("pattern")
    if not isinstance(name, str) or not isinstance(pattern, str) \
            or not name or not pattern:
        raise ValueError("%s: name and pattern are required" % where)
    extensions = tuple(ext.lower() for ext in
                       _strings(data.get("extensions"), where + ".extensions"))
    if not all(ext.startswith(".") for ext in extensions):
        raise ValueError("%s: an extension must start with a dot" % where)
    minimum = data.get("min")
    recommend = data.get("recommend", minimum)
    for value in (minimum, recommend):
        if not isinstance(value, int) or isinstance(value, bool) or value < 0:
            raise ValueError("%s: min/recommend must be counts" % where)
    words = (_strings(data["title_words"], where + ".title_words")
             if data.get("title_words") else ())
    kind = data.get("kind")
    if words and (not isinstance(kind, str) or not kind):
        raise ValueError("%s: title_words need a kind" % where)
    return FileSpec(name, pattern.lower(), extensions, minimum,
                    max(recommend, minimum), words, kind)


def load_items(path=None):
    """The nine items from the shipped data file (`paths.data_file`, which
    works the same from a checkout, a wheel and the frozen build), checked:
    a malformed file raises ValueError."""
    if path is None:
        from ledgerferry import paths
        path = paths.data_file(DATA_FILE)
    with open(path, encoding="utf-8") as handle:
        data = json.load(handle)
    raw = data.get("items") if isinstance(data, dict) else None
    if not isinstance(raw, list) or not raw:
        raise ValueError("%s: no items" % DATA_FILE)
    items, seen = [], set()
    for index, entry in enumerate(raw):
        where = "item %d" % (index + 1)
        if not isinstance(entry, dict):
            raise ValueError("%s: not an object" % where)
        item_id = entry.get("id")
        if not isinstance(item_id, str) or not item_id or item_id in seen:
            raise ValueError("%s: a missing or repeated id" % where)
        seen.add(item_id)
        for key in ("title", "why", "where"):
            if not isinstance(entry.get(key), str) or not entry[key]:
                raise ValueError("%s: %s is required" % (where, key))
        condition = entry.get("condition")
        if condition is not None and condition not in CONDITIONS:
            raise ValueError("%s: unknown condition %r" % (where, condition))
        files = entry.get("files")
        if not isinstance(files, list) or not files:
            raise ValueError("%s: no files" % where)
        specs = tuple(_spec(spec, "%s file %d" % (where, number))
                      for number, spec in enumerate(files, start=1))
        if not any(spec.min for spec in specs):
            raise ValueError("%s: no required file" % where)
        items.append(Item(
            item_id, entry.get("number", index + 1), entry["title"],
            entry["why"], entry["where"],
            _strings(entry.get("steps"), where + ".steps"),
            _strings(entry.get("warnings") or [], where + ".warnings")
            if entry.get("warnings") else (),
            specs, condition,
            _strings(entry.get("also_named") or [], where)
            if entry.get("also_named") else ()))
    return tuple(items)


def matches(spec, filename):
    """True when `filename` is one of `spec`'s files: an accepted extension
    and a stem the pattern matches, both in any case."""
    stem, ext = os.path.splitext(filename)
    return (ext.lower() in spec.extensions
            and fnmatch.fnmatchcase(stem.lower(), spec.pattern))


# ---------------------------------------------------------------------------
# Checking one file (its kind, never its content)
# ---------------------------------------------------------------------------

def _search_member(archive, member, needles, budget):
    """True when any of `needles` (lower-case bytes) is in `member`,
    searched in chunks; `budget` is a one-item list of bytes still allowed."""
    keep = max(len(needle) for needle in needles) - 1
    tail = b""
    with archive.open(member) as handle:
        while budget[0] > 0:
            chunk = handle.read(min(CHUNK, budget[0]))
            if not chunk:
                return False
            budget[0] -= len(chunk)
            window = tail + chunk.lower()
            if any(needle in window for needle in needles):
                return True
            tail = window[-keep:] if keep else b""
    return False


def _xlsx_has_title(archive, words):
    """True when a title word is in the shared strings, else in a worksheet
    (an exported report's title can sit in its page header there)."""
    needles = [word.lower().encode("utf-8") for word in words]
    names = archive.namelist()
    members = [name for name in names if name == XLSX_SHARED_STRINGS]
    members += sorted(name for name in names
                      if name.startswith("xl/worksheets/")
                      and name.endswith(".xml"))
    budget = [MAX_XLSX_SCAN_BYTES]
    for member in members:
        if _search_member(archive, member, needles, budget):
            return True
        if budget[0] <= 0:
            break
    return False


def _check_xlsx(path, spec):
    try:
        with zipfile.ZipFile(path) as archive:
            if XLSX_WORKBOOK not in archive.namelist():
                return BAD, "this is not an Excel workbook (.xlsx)"
            if spec.title_words and not _xlsx_has_title(archive,
                                                        spec.title_words):
                return BAD, "this does not look like %s" % spec.kind
    except zipfile.BadZipFile:
        return BAD, "this is not an Excel workbook (.xlsx), or it is damaged"
    except OSError:
        raise           # locked or vanished: check_file makes it BUSY
    except Exception:  # noqa: BLE001 -- zlib.error, EOFError and friends
        return BAD, "the workbook could not be read; it may be damaged"
    return OK, ""


def _check_signature(path, signature, what):
    with open(path, "rb") as handle:
        head = handle.read(len(signature))
    if head != signature:
        return BAD, "this is not %s" % what
    return OK, ""


def _decode(data, encoding, complete):
    """`data` decoded; when it is only the first part of the file
    (`complete` False), a character the cut split in two is left out
    instead of failing the whole check."""
    decoder = codecs.getincrementaldecoder(encoding)()
    return decoder.decode(data, final=complete)


def _decode_text(data, complete=True):
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return _decode(data, "utf-16", complete)
    if b"\x00" in data:
        raise UnicodeDecodeError("text", data, 0, 1, "a NUL byte")
    try:
        return _decode(data, "utf-8-sig", complete)
    except UnicodeDecodeError:
        return data.decode("cp1252")   # ANSI: Notepad's other choice


def _check_text(path):
    with open(path, "rb") as handle:
        data = handle.read(MAX_TEXT_BYTES + 1)
    complete = len(data) <= MAX_TEXT_BYTES
    try:
        text = _decode_text(data[:MAX_TEXT_BYTES], complete)
    except (UnicodeDecodeError, UnicodeError):
        return BAD, "this does not look like a text file"
    if not text.strip():
        return BAD, "the file is empty"
    return OK, ""


def check_file(path, spec, size=None):
    """The verdict on one file that matched `spec`: is it the kind of file
    it claims to be. A file that cannot be opened (still being written, held
    by another program) is BUSY, never BAD; one this account may not read
    (access denied) is BAD with its own reason."""
    try:
        if size is None:
            size = os.path.getsize(path)
        if size == 0:
            return Verdict(BAD, "the file is empty", 0)
        ext = os.path.splitext(path)[1].lower()
        if ext == ".xlsx":
            state, reason = _check_xlsx(path, spec)
        elif ext == ".pdf":
            state, reason = _check_signature(path, PDF_SIGNATURE, "a PDF file")
        elif ext == ".png":
            state, reason = _check_signature(path, PNG_SIGNATURE,
                                             "a PNG image")
        elif ext in (".txt", ".log"):
            state, reason = _check_text(path)
        else:
            state, reason = OK, ""
    except OSError as exc:
        if getattr(exc, "winerror", None) == ERROR_ACCESS_DENIED:
            # Not a file in the middle of being written (that is a sharing
            # violation, 32): this account may not read it, which a later
            # scan does not change.
            return Verdict(BAD, "LedgerFerry is not allowed to read this "
                                "file; save it again into the folder, or "
                                "check its permissions", size)
        return Verdict(BUSY, "the file is still being written or is open in "
                             "another program", size)
    return Verdict(state, reason, size)


# ---------------------------------------------------------------------------
# Scanning the folder
# ---------------------------------------------------------------------------

def folder_of(root):
    return os.path.join(root, FOLDER)


def list_files(folder):
    """{name: (size, mtime)} of the plain files in `folder` (metadata only;
    {} when it does not exist or cannot be listed)."""
    found = {}
    try:
        with os.scandir(folder) as entries:
            for entry in entries:
                with contextlib.suppress(OSError):
                    if entry.is_file(follow_symlinks=False):
                        info = entry.stat(follow_symlinks=False)
                        found[entry.name] = (info.st_size, info.st_mtime)
    except OSError:
        return {}
    return found


class Scanner:
    """Judges the matching files of one manual-exports folder, scan after
    scan. A file is opened only when its size or time changed since it was
    last judged, and only once it is stable: unchanged since the previous
    scan, or last written more than `STABLE_SECONDS` ago (so a one-off scan,
    the command line's, judges finished files at once)."""

    def __init__(self, items):
        self.items = items
        self.judged = {}    # name -> ((size, mtime), Verdict)
        self.seen = {}      # name -> (size, mtime) on the previous scan

    def scan(self, folder, now=None, listing=None):
        """{name: Verdict} for every file that matches an item's spec."""
        now = time.time() if now is None else now
        listing = list_files(folder) if listing is None else listing
        verdicts = {}
        for name, stamp in listing.items():
            spec = self._spec_for(name)
            if spec is None:
                continue
            cached = self.judged.get(name)
            if cached and cached[0] == stamp:
                verdicts[name] = cached[1]
                continue
            stable = (self.seen.get(name) == stamp
                      or now - stamp[1] >= STABLE_SECONDS)
            if not stable:
                verdicts[name] = Verdict(BUSY, "the file is still being "
                                               "written", stamp[0])
                continue
            verdict = check_file(os.path.join(folder, name), spec, stamp[0])
            if verdict.state != BUSY:
                self.judged[name] = (stamp, verdict)
            verdicts[name] = verdict
        self.seen = dict(listing)
        for name in list(self.judged):
            if name not in listing:
                del self.judged[name]
        return verdicts

    def _spec_for(self, name):
        for item in self.items:
            for spec in item.files:
                if matches(spec, name):
                    return spec
        return None


# ---------------------------------------------------------------------------
# Conditions, from the extract's manifest
# ---------------------------------------------------------------------------

def read_manifest(root):
    """The extract's `manifest.json` as a dict, or None."""
    try:
        with open(os.path.join(root, "manifest.json"),
                  encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return None
    return data if isinstance(data, dict) else None


def lead_refused(manifest):
    """True when the extract could not read `Lead` (an error entry for it,
    or a slice in error: QuickBooks' 3231 refusal), False when it read it
    without one, None when the manifest does not say (missing, unreadable,
    or a run that never asked for leads)."""
    if not isinstance(manifest, dict):
        return None
    for entry in manifest.get("errors") or []:
        if isinstance(entry, dict) and \
                str(entry.get("step") or "").split(":", 1)[0] == "Lead":
            return True
    types = manifest.get("types")
    lead = types.get("Lead") if isinstance(types, dict) else None
    if not isinstance(lead, dict):
        return None
    slices = lead.get("slices")
    states = [entry.get("status") for entry in
              (slices.values() if isinstance(slices, dict) else ())
              if isinstance(entry, dict)]
    if "error" in states:
        return True
    if states and all(state == "done" for state in states):
        return False
    return None


def condition_needed(item, manifest):
    """False when the item's condition says it is not needed; True
    otherwise (no condition, or one the manifest cannot answer)."""
    if item.condition == "lead_refused":
        return lead_refused(manifest) is not False
    return True


# ---------------------------------------------------------------------------
# The state file (the user's marks)
# ---------------------------------------------------------------------------

def state_path(root):
    return os.path.join(folder_of(root), STATE_FILE)


def empty_state():
    return {"version": STATE_VERSION, "marks": {}}


def load_state(root):
    """The user's marks. A missing, unreadable or malformed file, or a
    malformed mark, gives the default for it: never an error."""
    state = empty_state()
    try:
        with open(state_path(root), encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return state
    marks = data.get("marks") if isinstance(data, dict) else None
    if not isinstance(marks, dict):
        return state
    for item_id, mark in marks.items():
        if isinstance(item_id, str) and isinstance(mark, dict):
            note = mark.get("note")
            when = mark.get("marked_at")
            state["marks"][item_id] = {
                "note": note[:NOTE_LIMIT] if isinstance(note, str) else "",
                "marked_at": when if isinstance(when, str) else ""}
    return state


def save_state(root, state):
    """Write the marks atomically (a temp file, then replace), creating the
    manual-exports folder when needed (`ensure_folder`). Raises OSError or
    ValueError on failure."""
    folder = ensure_folder(root)
    path = os.path.join(folder, STATE_FILE)
    temp = path + ".tmp"
    marks = {item_id: {"note": str(mark.get("note") or "")[:NOTE_LIMIT],
                       "marked_at": str(mark.get("marked_at") or "")}
             for item_id, mark in (state.get("marks") or {}).items()}
    try:
        with open(temp, "w", encoding="utf-8", newline="\n") as handle:
            json.dump({"version": STATE_VERSION, "marks": marks}, handle,
                      indent=2, ensure_ascii=False)
            handle.write("\n")
        os.replace(temp, path)
    except OSError:
        with contextlib.suppress(OSError):
            os.remove(temp)
        raise
    return path


def mark_not_needed(state, item_id, note="", now=None):
    """`state` with `item_id` marked "not needed / empty" (a new dict)."""
    now = now or datetime.datetime.now()
    marks = dict(state.get("marks") or {})
    marks[item_id] = {"note": (note or "").strip()[:NOTE_LIMIT],
                      "marked_at": now.strftime("%Y-%m-%d %H:%M:%S")}
    return {"version": STATE_VERSION, "marks": marks}


def undo_mark(state, item_id):
    marks = dict(state.get("marks") or {})
    marks.pop(item_id, None)
    return {"version": STATE_VERSION, "marks": marks}


# ---------------------------------------------------------------------------
# The folder
# ---------------------------------------------------------------------------

_REPARSE = getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0x400)
# An ACE's flag for "came from the parent" (winnt.h INHERITED_ACE; pywin32's
# ntsecuritycon does not define it).
INHERITED_ACE = 0x10


def _is_reparse(path):
    info = os.lstat(path)
    return (stat.S_ISLNK(info.st_mode)
            or bool(getattr(info, "st_file_attributes", 0) & _REPARSE))


def ensure_folder(root):
    """`<root>\\manual-exports`, created when missing. Only the leaf is made
    (`os.mkdir`, never the root), with no permissions of its own: it takes
    the extract root's owner-only ACL by inheritance. A junction, link or
    file in its place is refused (ValueError); nothing is ever loosened."""
    folder = folder_of(root)
    try:
        os.mkdir(folder)
    except FileExistsError:
        pass
    if _is_reparse(folder) or not os.path.isdir(folder):
        raise ValueError("%s is not a plain folder" % folder)
    return folder


def acl_inherited(path):
    """True when `path`'s DACL is not protected and every entry in it is
    inherited (it carries exactly what its parent passes down), False when
    it has entries of its own or blocks inheritance, None when it cannot be
    told (no pywin32, a filesystem without ACLs)."""
    try:
        import win32security
        descriptor = win32security.GetNamedSecurityInfo(
            path, win32security.SE_FILE_OBJECT,
            win32security.DACL_SECURITY_INFORMATION)
        control, _revision = descriptor.GetSecurityDescriptorControl()
        dacl = descriptor.GetSecurityDescriptorDacl()
        if dacl is None or control & win32security.SE_DACL_PROTECTED:
            return False
        flags = [dacl.GetAce(index)[0][1]
                 for index in range(dacl.GetAceCount())]
    except Exception:  # noqa: BLE001 -- unknown, never an error
        return None
    return bool(flags) and all(flag & INHERITED_ACE for flag in flags)


def extract_folder_problem(root):
    """Why `root` cannot have a checklist, in plain words, or None. It must
    be a finished LedgerFerry extract (its manifest says it finished)."""
    if not root or not os.path.isdir(root):
        return "%s is not a folder." % root
    manifest = read_manifest(root)
    if manifest is None:
        return ("%s is not a LedgerFerry extract folder (it has no "
                "manifest.json)." % root)
    if not manifest.get("finished_at"):
        return ("The run in %s has not finished. Resume it first; the "
                "checklist is for a finished extract." % root)
    return None


# ---------------------------------------------------------------------------
# The checklist
# ---------------------------------------------------------------------------

def _plural(count, word):
    return "%d %s%s" % (count, word, "" if count == 1 else "s")


def waiting_name(spec):
    """How a missing file is named to the user: `06-users.txt`, `a file
    named like 07-cashflow-FY<year>.xlsx`, `... (or .pdf)`."""
    text = spec.name
    if "*" in spec.pattern:
        text = "a file named like " + text
    others = [ext for ext in spec.extensions
              if not spec.name.lower().endswith(ext)]
    if others:
        text += " (or %s)" % ", ".join(others)
    return text


def item_status(item, verdicts, mark=None, needed=True):
    """One item's status from the verdicts of the files in the folder
    (`{name: Verdict}`), the user's mark and the condition."""
    if mark is not None:
        note = mark.get("note") or ""
        return ItemStatus(item, NOT_NEEDED, ["Marked as not needed / empty "
                                             "by you."], note, False)
    if not needed:
        return ItemStatus(item, NOT_NEEDED, [
            "Not needed: the extract read QuickBooks' leads without a "
            "refusal."], "", True)
    details, bad, required_met = [], False, True
    for spec in item.files:
        names = sorted(name for name in verdicts if matches(spec, name))
        good = [name for name in names if verdicts[name].state == OK]
        for name in names:
            verdict = verdicts[name]
            if verdict.state == BAD:
                bad = True
                details.append("%s: %s." % (name, verdict.reason))
            elif verdict.state == BUSY:
                details.append("%s: %s; it is checked again shortly."
                               % (name, verdict.reason))
        if len(good) < spec.min:
            required_met = False
            if not names:
                details.append("Waiting for %s." % waiting_name(spec))
        elif spec.recommend > len(good) and good:
            details.append("%s found; %d recommended."
                           % (_plural(len(good), "file"), spec.recommend))
        if good:
            details.append("Found: %s." % ", ".join(good))
    if bad:
        status = CHECK
    elif required_met:
        status = DONE
    else:
        status = TODO
    return ItemStatus(item, status, details, "", False)


def checklist(root, items=None, scanner=None, state=None, manifest=None,
              now=None, listing=None):
    """[ItemStatus] for the extract `root`: its folder scanned (`scanner`
    keeps what it judged across calls), its state file and its manifest."""
    items = items if items is not None else load_items()
    scanner = scanner or Scanner(items)
    state = state if state is not None else load_state(root)
    if manifest is None:
        manifest = read_manifest(root)
    verdicts = scanner.scan(folder_of(root), now=now, listing=listing)
    return statuses_from(items, verdicts, state, manifest)


def statuses_from(items, verdicts, state, manifest):
    """[ItemStatus] from one scan's verdicts, the marks and the manifest
    (the window recomputes this at once after a mark, without a scan)."""
    marks = state.get("marks") or {}
    return [item_status(item, verdicts, marks.get(item.id),
                        condition_needed(item, manifest))
            for item in items]


def done_count(statuses):
    return sum(1 for status in statuses if status.status in COMPLETE)


def progress_text(statuses):
    """"4 of 9 done"."""
    return "%d of %d done" % (done_count(statuses), len(statuses))


def summary_line(statuses):
    """"Manual exports: 4 of 9 done." (the end summary's line)."""
    return "Manual exports: %s." % progress_text(statuses)


def all_complete(statuses):
    return all(status.status in COMPLETE for status in statuses)


def format_line(status):
    """One plain line per item for the command line: number, title, status
    and what is missing or wrong (names and verdicts, never content)."""
    item = status.item
    text = "%d. %s: %s" % (item.number, item.title,
                           STATUS_TEXT[status.status])
    if status.status == NOT_NEEDED:
        text += (" (the extract read the leads)" if status.auto
                 else " (marked by you)")
    elif status.details and status.status != DONE:
        text += " — " + " ".join(status.details)
    return text


def describe(item):
    """The plain text the window shows for a selected item."""
    lines = ["Why: " + item.why, "", "Where in QuickBooks: " + item.where,
             "", "Steps:"]
    lines += ["  %d. %s" % (number, step)
              for number, step in enumerate(item.steps, start=1)]
    if item.warnings:
        lines += ["", "Careful:"]
        lines += ["  • " + warning for warning in item.warnings]
    names = [spec.name + ("" if spec.min else " (optional)")
             for spec in item.files] + list(item.also_named)
    lines += ["", "Files: " + ", ".join(names)]
    return "\n".join(lines)
