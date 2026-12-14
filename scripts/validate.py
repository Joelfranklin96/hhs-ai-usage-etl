"""Compare output workbooks against the reference workbooks, cell by cell.

Checks, for every configured sheet: the sheet exists, every non-empty cell value matches
(numbers exactly unless --rel-tol is given, text, dates), and Excel table names/ranges match.

Run:  python -m scripts.validate [--rel-tol 0] [--max-diffs 20]
Exit code 0 when everything matches, 1 otherwise.
"""
from __future__ import annotations

import argparse
import logging
import math
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Sequence

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from scripts import config
from scripts.logging_setup import configure_logging

log = logging.getLogger(__name__)

Cells = dict[tuple[int, int], Any]


@dataclass(frozen=True)
class CellDiff:
    coordinate: str
    expected: Any
    actual: Any


@dataclass(frozen=True)
class SheetResult:
    sheet: str
    cells_compared: int
    diffs: tuple[CellDiff, ...]
    table_issues: tuple[str, ...]

    @property
    def passed(self) -> bool:
        return not self.diffs and not self.table_issues


@dataclass(frozen=True)
class WorkbookResult:
    name: str
    output: Path
    reference: Path
    missing: tuple[str, ...]
    sheets: tuple[SheetResult, ...]

    @property
    def passed(self) -> bool:
        return not self.missing and all(s.passed for s in self.sheets)


# --------------------------------------------------------------------------- #
# Comparison
# --------------------------------------------------------------------------- #
def non_empty_cells(ws: Worksheet) -> Cells:
    return {
        (r, c): value
        for r, row in enumerate(ws.iter_rows(values_only=True), start=1)
        for c, value in enumerate(row, start=1)
        if value is not None
    }


def is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def values_match(expected: Any, actual: Any, rel_tol: float) -> bool:
    if is_number(expected) and is_number(actual):
        return expected == actual or (rel_tol > 0 and math.isclose(expected, actual, rel_tol=rel_tol, abs_tol=1e-15))
    if isinstance(expected, datetime) and isinstance(actual, datetime):
        return abs((expected - actual).total_seconds()) < 1e-3
    return type(expected) is type(actual) and expected == actual


def cell_diffs(expected: Cells, actual: Cells, rel_tol: float) -> tuple[CellDiff, ...]:
    return tuple(
        CellDiff(f"{get_column_letter(c)}{r}", expected.get((r, c)), actual.get((r, c)))
        for r, c in sorted(expected.keys() | actual.keys())
        if not values_match(expected.get((r, c)), actual.get((r, c)), rel_tol)
    )


def table_definitions(ws: Worksheet) -> dict[str, str]:
    return {name: ws.tables[name].ref for name in ws.tables}


def table_issues(expected: Worksheet, actual: Worksheet) -> tuple[str, ...]:
    want, got = table_definitions(expected), table_definitions(actual)
    return tuple(
        f"table {name!r}: expected {want.get(name)}, got {got.get(name)}"
        for name in sorted(want.keys() | got.keys())
        if want.get(name) != got.get(name)
    )


def compare_sheet(expected: Worksheet, actual: Worksheet, rel_tol: float) -> SheetResult:
    want, got = non_empty_cells(expected), non_empty_cells(actual)
    return SheetResult(
        sheet=expected.title,
        cells_compared=len(want.keys() | got.keys()),
        diffs=cell_diffs(want, got, rel_tol),
        table_issues=table_issues(expected, actual),
    )


def compare_workbooks(name: str, output: Path, reference: Path, sheets: Sequence[str],
                      rel_tol: float = 0.0) -> WorkbookResult:
    if not output.exists():
        return WorkbookResult(name, output, reference, tuple(sheets), ())
    out_wb = openpyxl.load_workbook(output, data_only=True)
    ref_wb = openpyxl.load_workbook(reference, data_only=True)
    missing = tuple(s for s in sheets if s not in out_wb.sheetnames or s not in ref_wb.sheetnames)
    unexpected = tuple(s for s in out_wb.sheetnames if s not in sheets)
    results = tuple(compare_sheet(ref_wb[s], out_wb[s], rel_tol) for s in sheets if s not in missing)
    return WorkbookResult(name, output, reference, missing + tuple(f"(unexpected) {s}" for s in unexpected), results)


# --------------------------------------------------------------------------- #
# Reporting
# --------------------------------------------------------------------------- #
def numeric_gap(diffs: Sequence[CellDiff]) -> float:
    gaps = [abs(d.expected - d.actual) for d in diffs if is_number(d.expected) and is_number(d.actual)]
    return max(gaps, default=0.0)


def format_report(result: WorkbookResult, max_diffs: int) -> str:
    status = "PASS" if result.passed else "FAIL"
    lines = [f"[{status}] {result.name}: {result.output} vs {result.reference}"]
    lines += [f"    missing sheet: {s}" for s in result.missing]
    for sheet in result.sheets:
        mark = "ok  " if sheet.passed else "DIFF"
        lines.append(f"    {mark} {sheet.sheet!r}: {sheet.cells_compared} cells, {len(sheet.diffs)} differences"
                     + (f", max numeric gap {numeric_gap(sheet.diffs):.3e}" if sheet.diffs else ""))
        lines += [f"         {d.coordinate}: expected {d.expected!r}, got {d.actual!r}" for d in sheet.diffs[:max_diffs]]
        lines += [f"         {issue}" for issue in sheet.table_issues]
    return "\n".join(lines)


def validate_all(targets=config.VALIDATION_TARGETS, rel_tol: float = 0.0) -> tuple[WorkbookResult, ...]:
    return tuple(compare_workbooks(name, out, ref, sheets, rel_tol) for name, out, ref, sheets in targets)


def report_and_status(results: Sequence[WorkbookResult], max_diffs: int) -> int:
    for result in results:
        (log.info if result.passed else log.error)("\n%s", format_report(result, max_diffs))
    return 0 if all(r.passed for r in results) else 1


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--rel-tol", type=float, default=0.0, help="relative tolerance for numbers (default: exact)")
    parser.add_argument("--max-diffs", type=int, default=20, help="differences to print per sheet")
    args = parser.parse_args(argv)
    configure_logging()
    return report_and_status(validate_all(rel_tol=args.rel_tol), args.max_diffs)


if __name__ == "__main__":
    raise SystemExit(main())
