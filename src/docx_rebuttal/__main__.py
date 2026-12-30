"""Entry point for `python -m docx_rebuttal`."""

import sys

from .cli import main

if __name__ == "__main__":
    sys.exit(main())
