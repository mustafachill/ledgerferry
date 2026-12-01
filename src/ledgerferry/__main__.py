"""`python -m ledgerferry ...` is the same as the `ledgerferry` command."""

import sys

from ledgerferry.cli import main

if __name__ == "__main__":
    sys.exit(main())
