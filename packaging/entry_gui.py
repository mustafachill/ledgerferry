"""Entry point of LedgerFerry.exe, the windowed (no console) program.

`--smoke-test` builds the window, pumps its events for a moment, closes it and
exits 0; the build script uses it to prove the frozen program starts. Without
it the window opens and stays until it is closed. An error is left to
PyInstaller's own error box (there is no console to print it to).
"""

import sys


def main():
    from ledgerferry import cli, gui
    # No console here: stdout/stderr are usually None (left alone), but when
    # they are redirected they get the same UTF-8 setup as the console exe.
    cli.configure_stdio()
    if sys.argv[1:] == ["--smoke-test"]:
        return gui.smoke_test()
    return gui.main()


if __name__ == "__main__":
    sys.exit(main())
