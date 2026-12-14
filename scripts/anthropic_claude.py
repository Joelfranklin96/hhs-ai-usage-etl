"""Build data/output/anthropic/claude_output.xlsx from the raw Claude analytics cost report.

How each sheet is derived from the raw workbook:
  * export_info       - '<org> export_info' key/value sheet transposed into one row; timestamps
                        converted from UTC to local time ('from'/'to' kept as local dates).
  * User_data         - 'User_data' table on 'Cost Report' (cached values). Rows whose User ID
                        appears in more than one organization come first, then the rest; both
                        groups keep the raw order (this is the order the reference was saved in).
  * Cost_by_Div       - 'Cost_by_Div' table on 'Cost Report', unchanged.
  * Div_by_Model      - 'Div_by_Model' table on 'Cost Report', unchanged (includes the Total row).
  * Model_Div         - configured '<org> by_model' sheets stacked, tagged with Division and org id
                        ('Custom'), sorted by model then Division; Spend looked up in Div_by_Model.
  * Brian Calculation - per model: Spend = SUM of Div_by_Model column over organizations,
                        tokens = all token types summed from Model_Div, Usage % = token share.

Run:  python -m scripts.anthropic_claude [--raw PATH] [--output PATH]
"""
from __future__ import annotations

import argparse
import logging
from datetime import datetime
from pathlib import Path
from typing import Any, Mapping, Sequence
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl.workbook.workbook import Workbook

from scripts import config
from scripts.excel_io import (
    COMMA_0DP, CURRENCY_2DP, PERCENT_2DP, SheetSpec, frame_rows, load_values_workbook,
    read_key_value_sheet, read_sheet, read_table, write_workbook,
)
from scripts.excel_math import excel_sum, safe_divide
from scripts.logging_setup import configure_logging

log = logging.getLogger(__name__)

TOTAL_LABEL = "Total"
DATETIME_FORMAT = "m/d/yy h:mm"
DATE_FORMAT = "mm-dd-yy"


# --------------------------------------------------------------------------- #
# export_info
# --------------------------------------------------------------------------- #
def parse_utc(text: str) -> datetime:
    return datetime.fromisoformat(text.replace("Z", "+00:00"))


def to_local_datetime(text: str, tz: ZoneInfo) -> datetime:
    return parse_utc(text).astimezone(tz).replace(tzinfo=None)


def to_local_date(text: str, tz: ZoneInfo) -> datetime:
    local = to_local_datetime(text, tz)
    return datetime(local.year, local.month, local.day)


def export_info_values(raw: Mapping[str, Any], fields: Sequence[str], tz: ZoneInfo) -> tuple[Any, ...]:
    converters = {"exported_at": lambda v: to_local_datetime(v, tz),
                  "from": lambda v: to_local_date(v, tz),
                  "to": lambda v: to_local_date(v, tz)}
    return tuple(converters.get(f, lambda v: v)(raw[f]) for f in fields)


def export_info_sheet(wb: Workbook) -> SheetSpec:
    fields = config.CLAUDE_EXPORT_INFO_FIELDS
    raw = read_key_value_sheet(wb, config.CLAUDE_EXPORT_INFO_SHEET)
    values = export_info_values(raw, fields, ZoneInfo(config.CLAUDE_LOCAL_TIMEZONE))
    column = {f: chr(ord("B") + i) for i, f in enumerate(fields)}
    return SheetSpec(
        title="export_info",
        header=("key", *fields),
        rows=(("value", *values),),
        table_name="export_info",
        number_formats=((f"{column['exported_at']}2", DATETIME_FORMAT),
                        (f"{column['from']}2", DATE_FORMAT),
                        (f"{column['to']}2", DATE_FORMAT)),
        column_widths=(("A", 6.2), ("B", 14.6), ("C", 8.1), ("D", 40.2), ("E", 39.5),
                       ("F", 11.8), ("G", 9.9), ("H", 8.5), ("I", 9.5)),
    )


# --------------------------------------------------------------------------- #
# Tables copied from 'Cost Report'
# --------------------------------------------------------------------------- #
def report_table(wb: Workbook, table: str) -> pd.DataFrame:
    return read_table(wb, config.CLAUDE_REPORT_SHEET, table)


def ensure_cached_values(frame: pd.DataFrame, table: str) -> pd.DataFrame:
    if frame.isna().any().any():
        raise ValueError(
            f"Table {table!r} has empty cells. The raw workbook was probably saved without cached "
            "formula results; open it in Excel, let it calculate, save, and re-run."
        )
    return frame


def order_users(users: pd.DataFrame) -> pd.DataFrame:
    shared = users["User ID"].duplicated(keep=False)
    return pd.concat([users[shared], users[~shared]], ignore_index=True)


def user_data_sheet(users: pd.DataFrame) -> SheetSpec:
    return SheetSpec(
        title="User_data",
        header=tuple(users.columns),
        rows=frame_rows(users),
        table_name="User_data",
        column_widths=(("A", 38.4), ("B", 39.9), ("C", 10.8), ("D", 13.9), ("E", 18.8), ("F", 22.2),
                       ("G", 21.6), ("H", 15.5), ("I", 18.4), ("J", 14.0), ("K", 21.0)),
    )


def cost_by_div_sheet(cost_by_div: pd.DataFrame) -> SheetSpec:
    return SheetSpec(
        title="Cost_by_Div",
        header=tuple(cost_by_div.columns),
        rows=frame_rows(cost_by_div),
        table_name="Cost_by_Div",
        column_widths=(("A", 38.4), ("B", 39.8), ("C", 15.9), ("D", 13.2), ("E", 19.2), ("F", 10.8),
                       ("G", 14.5), ("H", 19.5), ("I", 22.8), ("J", 22.2), ("K", 16.0), ("L", 21.9)),
    )


def div_by_model_sheet(div_by_model: pd.DataFrame) -> SheetSpec:
    last_row = len(div_by_model) + 1
    return SheetSpec(
        title="Div_by_Model",
        header=tuple(div_by_model.columns),
        rows=frame_rows(div_by_model),
        table_name="Div_by_Model",
        number_formats=((f"C2:L{last_row}", CURRENCY_2DP),),
        column_widths=(("A", 38.4), ("B", 39.8), ("C", 10.6), ("D", 12.1), ("G", 11.1), ("H", 12.2),
                       ("I", 11.1), ("J", 11.0), ("L", 12.1)),
    )


# --------------------------------------------------------------------------- #
# Model_Div
# --------------------------------------------------------------------------- #
def organization_rows(div_by_model: pd.DataFrame) -> pd.DataFrame:
    return div_by_model[div_by_model["Organization"] != TOTAL_LABEL]


def model_columns(div_by_model: pd.DataFrame) -> tuple[str, ...]:
    return tuple(c for c in div_by_model.columns if c not in ("Organization", "Org ID", TOTAL_LABEL))


def org_by_model(wb: Workbook, prefix: str, division: str) -> pd.DataFrame:
    org_id = read_key_value_sheet(wb, f"{prefix} export_info")["org_id"]
    return read_sheet(wb, f"{prefix} by_model").assign(Division=division, Custom=org_id)


def lookup_spend(div_by_model: pd.DataFrame, display_name: str, org_id: str) -> float:
    """SUMPRODUCT((header = display_name) * (Org ID = org_id) * values) over Div_by_Model."""
    if display_name not in model_columns(div_by_model):
        return 0
    return excel_sum(div_by_model.loc[div_by_model["Org ID"] == org_id, display_name].tolist())


def build_model_div(wb: Workbook, div_by_model: pd.DataFrame,
                    orgs: Sequence[tuple[str, str]]) -> pd.DataFrame:
    frames = [f for f in (org_by_model(wb, prefix, division) for prefix, division in orgs) if not f.empty]
    stacked = pd.concat(frames, ignore_index=True).sort_values(["model", "Division"], kind="stable")
    spend = [lookup_spend(div_by_model, name, org_id)
             for name, org_id in zip(stacked["display_name"], stacked["Custom"])]
    return stacked.assign(Spend=spend).reset_index(drop=True)


def unlisted_by_model_orgs(wb: Workbook, orgs: Sequence[tuple[str, str]]) -> tuple[str, ...]:
    listed = {prefix for prefix, _ in orgs}
    suffix = " by_model"
    return tuple(
        name[: -len(suffix)] for name in wb.sheetnames
        if name.endswith(suffix) and name[: -len(suffix)] not in listed
        and name[: -len(suffix)] != "HHS-Tenant" and wb[name].max_row > 1
    )


def model_div_sheet(model_div: pd.DataFrame) -> SheetSpec:
    return SheetSpec(
        title="Model_Div",
        header=tuple(model_div.columns),
        rows=frame_rows(model_div),
        table_name="Model_Div",
        number_formats=((f"L1:L{len(model_div) + 1}", CURRENCY_2DP),),
        column_widths=(("A", 16.0), ("B", 14.9), ("C", 13.5), ("D", 10.4), ("E", 14.4), ("F", 19.8),
                       ("G", 24.0), ("H", 23.4), ("I", 15.8), ("J", 9.8), ("K", 39.8), ("L", 12.1)),
    )


# --------------------------------------------------------------------------- #
# Brian Calculation
# --------------------------------------------------------------------------- #
def model_tokens(model_div: pd.DataFrame, display_name: str, token_columns: Sequence[str]) -> int:
    rows = model_div[model_div["display_name"] == display_name]
    return sum(int(sum(rows[c].tolist())) for c in token_columns)


def brian_calculation_sheet(div_by_model: pd.DataFrame, model_div: pd.DataFrame) -> SheetSpec:
    models = model_columns(div_by_model)
    orgs = organization_rows(div_by_model)
    spends = [excel_sum(orgs[m].tolist()) for m in models]
    tokens = [model_tokens(model_div, m, config.CLAUDE_TOKEN_COLUMNS) for m in models]
    total_tokens = sum(tokens)
    shares = [safe_divide(t, total_tokens) for t in tokens]
    last, total_row = len(models) + 1, len(models) + 2
    return SheetSpec(
        title="Brian Calculation",
        header=("display_name", "Spend", "Usage %", "Calculations"),
        rows=(*zip(models, spends, shares, tokens),
              (None, excel_sum(spends), excel_sum(shares), total_tokens)),
        number_formats=((f"A2:B{last}", CURRENCY_2DP), (f"B{total_row}", CURRENCY_2DP),
                        (f"C2:C{last}", PERCENT_2DP), (f"C{total_row}", COMMA_0DP),
                        (f"D2:D{total_row}", COMMA_0DP)),
        column_widths=(("A", 13.1), ("B", 16.4), ("C", 12.5), ("D", 16.4)),
    )


# --------------------------------------------------------------------------- #
# Orchestration
# --------------------------------------------------------------------------- #
def build_claude(raw_path: Path = config.CLAUDE_RAW_FILE, output_path: Path = config.CLAUDE_OUTPUT_FILE) -> Path:
    log.info("Claude: loading %s", raw_path.name)
    wb = load_values_workbook(raw_path)

    users = order_users(ensure_cached_values(report_table(wb, config.CLAUDE_USER_TABLE), config.CLAUDE_USER_TABLE))
    cost_by_div = ensure_cached_values(report_table(wb, config.CLAUDE_COST_BY_DIV_TABLE),
                                       config.CLAUDE_COST_BY_DIV_TABLE)
    div_by_model = ensure_cached_values(report_table(wb, config.CLAUDE_DIV_BY_MODEL_TABLE),
                                        config.CLAUDE_DIV_BY_MODEL_TABLE)
    model_div = build_model_div(wb, div_by_model, config.CLAUDE_MODEL_DIV_ORGS)
    log.info("Claude: %d users, %d organizations, %d model/division rows",
             len(users), len(cost_by_div), len(model_div))

    skipped = unlisted_by_model_orgs(wb, config.CLAUDE_MODEL_DIV_ORGS)
    if skipped:
        log.warning("Claude: by_model sheets with usage not in CLAUDE_MODEL_DIV_ORGS are left out of "
                    "Model_Div and the Brian Calculation token counts: %s", ", ".join(skipped))

    sheets = (
        export_info_sheet(wb),
        user_data_sheet(users),
        cost_by_div_sheet(cost_by_div),
        div_by_model_sheet(div_by_model),
        model_div_sheet(model_div),
        brian_calculation_sheet(div_by_model, model_div),
    )
    path = write_workbook(output_path, sheets)
    log.info("Claude: wrote %s", path)
    return path


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--raw", type=Path, default=config.CLAUDE_RAW_FILE)
    parser.add_argument("--output", type=Path, default=config.CLAUDE_OUTPUT_FILE)
    args = parser.parse_args(argv)
    configure_logging()
    build_claude(args.raw, args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
