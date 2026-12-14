"""Reading raw workbooks and writing output workbooks."""
from __future__ import annotations

import math
import re
import shutil
import tempfile
import zipfile
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterator, Sequence

import numpy as np
import openpyxl
import openpyxl.cell._writer as cell_writer
import pandas as pd
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

Row = tuple[Any, ...]

CURRENCY_2DP = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'
CURRENCY_6DP = '_("$"* #,##0.000000_);_("$"* \\(#,##0.000000\\);_("$"* "-"??_);_(@_)'
COMMA_0DP = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)'
PERCENT_2DP = "0.00%"


@dataclass(frozen=True)
class SheetSpec:
    """Everything needed to render one worksheet."""

    title: str
    header: Row
    rows: tuple[Row, ...]
    table_name: str | None = None
    table_style: str = "TableStyleMedium7"
    number_formats: tuple[tuple[str, str], ...] = ()  # (cell range, number format)
    column_widths: tuple[tuple[str, float], ...] = ()  # (column letter, width)


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #
def load_values_workbook(path: Path) -> Workbook:
    """Open a workbook with cached formula results instead of formulas."""
    return openpyxl.load_workbook(path, data_only=True)


def range_values(ws: Worksheet, ref: str) -> list[Row]:
    return [tuple(cell.value for cell in row) for row in ws[ref]]


def read_table(wb: Workbook, sheet: str, table: str) -> pd.DataFrame:
    ws = wb[sheet]
    if table not in ws.tables:
        raise KeyError(f"Table {table!r} not found on sheet {sheet!r}")
    header, *body = range_values(ws, ws.tables[table].ref)
    return pd.DataFrame(body, columns=list(header))


def read_sheet(wb: Workbook, sheet: str) -> pd.DataFrame:
    """Read a sheet whose first row is the header."""
    header, *body = list(wb[sheet].iter_rows(values_only=True))
    return pd.DataFrame(body, columns=list(header))


def read_key_value_sheet(wb: Workbook, sheet: str) -> dict[str, Any]:
    _, *body = list(wb[sheet].iter_rows(min_col=1, max_col=2, values_only=True))
    return {key: value for key, value in body if key is not None}


def to_python(value: Any) -> Any:
    """Convert numpy/pandas scalars into plain values openpyxl writes exactly."""
    if isinstance(value, np.generic):
        value = value.item()
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    if isinstance(value, float) and math.isnan(value):
        return None
    return value


def frame_rows(frame: pd.DataFrame) -> tuple[Row, ...]:
    return tuple(tuple(to_python(v) for v in row) for row in frame.itertuples(index=False, name=None))


# --------------------------------------------------------------------------- #
# Writing
# --------------------------------------------------------------------------- #
def table_ref(spec: SheetSpec) -> str:
    return f"A1:{get_column_letter(len(spec.header))}{len(spec.rows) + 1}"


def _render_sheet(ws: Worksheet, spec: SheetSpec) -> None:
    for row in (spec.header, *spec.rows):
        ws.append(list(row))
    for cell_range, number_format in spec.number_formats:
        min_col, min_row, max_col, max_row = range_boundaries(cell_range)
        for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
            for cell in row:
                cell.number_format = number_format
    for column, width in spec.column_widths:
        ws.column_dimensions[column].width = width
    if spec.table_name:
        table = Table(displayName=spec.table_name, ref=table_ref(spec))
        table.tableStyleInfo = TableStyleInfo(name=spec.table_style, showRowStripes=True)
        ws.add_table(table)


def _empty_string_cells(spec: SheetSpec) -> tuple[str, ...]:
    return tuple(
        f"{get_column_letter(c)}{r}"
        for r, row in enumerate((spec.header, *spec.rows), start=1)
        for c, value in enumerate(row, start=1)
        if value == ""
    )


def _with_inline_empty_strings(sheet_xml: str, coordinates: Sequence[str]) -> str:
    def patch(xml: str, coordinate: str) -> str:
        def rewrite(match: re.Match) -> str:
            attrs = re.sub(r'\s+t="[^"]*"', "", match.group("attrs"))
            return f'<c r="{coordinate}"{attrs} t="inlineStr"><is><t></t></is></c>'

        return re.sub(rf'<c r="{coordinate}"(?P<attrs>[^>]*?)\s*(?:/>|></c>)', rewrite, xml, count=1)

    result = sheet_xml
    for coordinate in coordinates:
        result = patch(result, coordinate)
    return result


def _restore_empty_strings(path: Path, specs: Sequence[SheetSpec]) -> None:
    """openpyxl writes "" as a blank cell; rewrite those cells as real empty strings."""
    targets = {
        f"xl/worksheets/sheet{index}.xml": cells
        for index, spec in enumerate(specs, start=1)
        if (cells := _empty_string_cells(spec))
    }
    if not targets:
        return
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False, dir=path.parent) as tmp:
        tmp_path = Path(tmp.name)
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename in targets:
                data = _with_inline_empty_strings(data.decode("utf-8"), targets[item.filename]).encode("utf-8")
            dst.writestr(item, data)
    shutil.move(tmp_path, path)


@contextmanager
def _full_precision_floats() -> Iterator[None]:
    """openpyxl writes numbers with '%.16g', dropping the 17th significant digit Excel keeps."""
    original = cell_writer.safe_string
    cell_writer.safe_string = lambda value: repr(value) if isinstance(value, float) else original(value)
    try:
        yield
    finally:
        cell_writer.safe_string = original


def write_workbook(path: Path, specs: Sequence[SheetSpec]) -> Path:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for spec in specs:
        _render_sheet(wb.create_sheet(spec.title), spec)
    path.parent.mkdir(parents=True, exist_ok=True)
    with _full_precision_floats():
        wb.save(path)
    _restore_empty_strings(path, specs)
    return path
