"""Entry point of ledgerferry-cli.exe, the console program (the same
command line as `ledgerferry`; the window starts it as its child process)."""

import sys

from ledgerferry.cli import main

if __name__ == "__main__":
    sys.exit(main())
