"""Build every vendor output workbook, then validate them against the references.

Run:  python -m scripts.run_all [--skip-validation]
"""
from __future__ import annotations

import argparse
from typing import Sequence

from scripts.anthropic_claude import build_claude
from scripts.google_gemini import build_gemini
from scripts.logging_setup import configure_logging
from scripts.validate import report_and_status, validate_all


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--skip-validation", action="store_true")
    args = parser.parse_args(argv)
    configure_logging()
    build_gemini()
    build_claude()
    return 0 if args.skip_validation else report_and_status(validate_all(), max_diffs=20)


if __name__ == "__main__":
    raise SystemExit(main())
