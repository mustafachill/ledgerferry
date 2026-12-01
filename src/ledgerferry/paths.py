"""Every path LedgerFerry reads or writes outside an extract root, in one place.

- Bundled data (the vendored schema name lists) is read through
  `importlib.resources`, so it is found the same way from a source checkout,
  an installed wheel and a PyInstaller one-folder build.
- Per-user state (spike baselines) lives under `%LOCALAPPDATA%\\LedgerFerry`.
- A new extract root is created under `%USERPROFILE%\\LedgerFerry` unless
  the caller names one (not under Documents, which OneDrive's folder backup
  often moves into the cloud).

`LEDGERFERRY_HOME`, when set, relocates both per-user directories under it
(`<home>` for the data, `<home>\\extracts` for new extract roots). The test
suite sets it to a temporary directory so it never writes into the real
profile; an operator may set it to keep everything in one place.
"""

import importlib.resources
import os

APP_DIR_NAME = "LedgerFerry"
HOME_ENV = "LEDGERFERRY_HOME"
DATA_PACKAGE = __package__ or "ledgerferry"


def data_file(name):
    """The path of a bundled data file (`ledgerferry/data/<name>`), as str.

    The package is always on a real filesystem here (a checkout, a wheel
    unpacked into site-packages, or PyInstaller's one-folder `_internal`
    tree), so the resource is a plain file that `open()` can read.
    """
    return os.fspath(importlib.resources.files(DATA_PACKAGE) / "data" / name)


def _home_override():
    home = os.environ.get(HOME_ENV, "").strip()
    return os.path.abspath(home) if home else None


def user_data_dir():
    """`%LOCALAPPDATA%\\LedgerFerry` (or `$LEDGERFERRY_HOME`)."""
    home = _home_override()
    if home:
        return home
    base = (os.environ.get("LOCALAPPDATA")
            or os.path.join(os.path.expanduser("~"), "AppData", "Local"))
    return os.path.join(base, APP_DIR_NAME)


def baselines_dir():
    """Where `count` writes its spike results and `extract` looks for the
    newest one: `user_data_dir()\\baselines`."""
    return os.path.join(user_data_dir(), "baselines")


def profile_dir():
    """The user's profile folder: `%USERPROFILE%`, else `~`."""
    return os.environ.get("USERPROFILE") or os.path.expanduser("~")


def default_extract_parent():
    """The directory a new extract root is created in when none is named:
    `%USERPROFILE%\\LedgerFerry` (or `$LEDGERFERRY_HOME\\extracts`).

    Not the Documents folder: OneDrive's folder backup redirects Documents
    into OneDrive on many PCs, and an extract there would be uploaded."""
    home = _home_override()
    if home:
        return os.path.join(home, "extracts")
    return os.path.join(profile_dir(), APP_DIR_NAME)


# The environment variables the OneDrive client sets to its folders (personal
# and work/school accounts).
ONEDRIVE_ENV = ("OneDrive", "OneDriveConsumer", "OneDriveCommercial")


def onedrive_folder(path, environ=None):
    """The OneDrive folder `path` lies in, or None. Lexical only (no
    filesystem call): `path` is inside one of the `ONEDRIVE_ENV` folders, or
    one of its components starts with `OneDrive` (`OneDrive`,
    `OneDrive - Contoso`), any case."""
    environ = os.environ if environ is None else environ
    full = os.path.abspath(path)
    key = os.path.normcase(full)
    for name in ONEDRIVE_ENV:
        base = (environ.get(name) or "").strip()
        if not base:
            continue
        base = os.path.abspath(base)
        base_key = os.path.normcase(base).rstrip("\\/")
        if key == base_key or key.startswith(base_key + os.sep):
            return base
    drive, rest = os.path.splitdrive(full)
    parts = [part for part in rest.split(os.sep) if part]
    for index, part in enumerate(parts):
        if part.lower().startswith("onedrive"):
            return os.path.join(drive + os.sep, *parts[:index + 1])
    return None
