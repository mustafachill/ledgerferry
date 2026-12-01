# PyInstaller spec: one folder, dist/LedgerFerry/, holding two programs that
# share the same runtime files:
#   LedgerFerry.exe      windowed (no console), the window
#   ledgerferry-cli.exe  console, the command line (the window runs it as its
#                        child process: ledgerferry.gui.CLI_EXE)
# Run through scripts/build.ps1 (it installs the pinned tools first).

import os

import ledgerferry
from packaging.version import Version
from PyInstaller.config import CONF
from PyInstaller.utils.hooks import collect_data_files
from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo, StringFileInfo, StringStruct, StringTable, VarFileInfo,
    VarStruct, VSVersionInfo)

HERE = SPECPATH                      # noqa: F821 (set by PyInstaller)
BUILD = CONF["workpath"]
os.makedirs(BUILD, exist_ok=True)

VERSION = ledgerferry.__version__
# The numeric file version is the release segment only (0.1.0 -> 0.1.0.0): a
# pre-release or post-release marker (rc1, .post2) never becomes a 4th number.
numbers = list(Version(VERSION).release[:4])
numbers += [0] * (4 - len(numbers))
VERSION_TUPLE = tuple(numbers)

AUTHOR = "Mustafa Cil"
DESCRIPTION = "Reads QuickBooks Desktop company files"


def version_info(original_name):
    return VSVersionInfo(
        ffi=FixedFileInfo(filevers=VERSION_TUPLE, prodvers=VERSION_TUPLE,
                          mask=0x3F, flags=0x0, OS=0x40004, fileType=0x1,
                          subtype=0x0, date=(0, 0)),
        kids=[
            StringFileInfo([StringTable("040904B0", [
                StringStruct("CompanyName", AUTHOR),
                StringStruct("FileDescription", DESCRIPTION),
                StringStruct("FileVersion", VERSION),
                StringStruct("InternalName", original_name),
                StringStruct("LegalCopyright", "Copyright (c) " + AUTHOR),
                StringStruct("OriginalFilename", original_name + ".exe"),
                StringStruct("ProductName", "LedgerFerry"),
                StringStruct("ProductVersion", VERSION),
            ])]),
            VarFileInfo([VarStruct("Translation", [1033, 1200])]),
        ])


def write_version_file(original_name):
    path = os.path.join(BUILD, original_name + ".version.txt")
    with open(path, "w", encoding="utf-8") as handle:
        handle.write(str(version_info(original_name)))
    return path


icon_path = os.path.join(BUILD, "ledgerferry.ico")
import runpy
runpy.run_path(os.path.join(HERE, "make_icon.py"), run_name="icon")["main"](
    icon_path)

analysis = Analysis(
    [os.path.join(HERE, "entry_gui.py"), os.path.join(HERE, "entry_cli.py")],
    pathex=[],
    binaries=[],
    # ledgerferry/data/*.txt and *.json: read through importlib.resources.
    datas=collect_data_files("ledgerferry",
                             includes=["data/*.txt", "data/*.json"]),
    hiddenimports=["win32com.client", "win32api", "win32security",
                   "pywintypes", "pythoncom", "win32file", "ntsecuritycon",
                   "tkinter", "tkinter.ttk", "tkinter.filedialog",
                   "tkinter.messagebox", "tkinter.font"],
    hookspath=[],
    runtime_hooks=[],
    excludes=["tests", "tools", "unittest", "pytest", "setuptools",
              "pkg_resources", "distutils", "pip", "pydoc", "doctest"],
    noarchive=False,
)
pyz = PYZ(analysis.pure)

# One Analysis, two programs: each gets the runtime hooks and its own entry.
gui_scripts = [s for s in analysis.scripts if s[0] != "entry_cli"]
cli_scripts = [s for s in analysis.scripts if s[0] != "entry_gui"]

gui_exe = EXE(
    pyz, gui_scripts, [],
    exclude_binaries=True,
    name="LedgerFerry",
    console=False,
    upx=False,
    icon=icon_path,
    version=write_version_file("LedgerFerry"),
)
cli_exe = EXE(
    pyz, cli_scripts, [],
    exclude_binaries=True,
    name="ledgerferry-cli",
    console=True,
    upx=False,
    icon=icon_path,
    version=write_version_file("ledgerferry-cli"),
)

coll = COLLECT(
    gui_exe, cli_exe,
    analysis.binaries, analysis.datas,
    strip=False, upx=False,
    name="LedgerFerry",
)
