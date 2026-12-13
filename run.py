"""One command: python run.py  (demo data)  |  python run.py --sales ... --items ..."""

import sys

from pos_reports.cli import main

if __name__ == "__main__":
    sys.exit(main())
