"""Build data/output/google/gemini_output.xlsx from the raw CSV.

Replicates the reference workbook's sheets and formulas:
  * Usage report  = the raw CSV rows plus
                      Draft Division = first label of the e-mail domain, upper-cased; no domain -> "",
                      Division       = Draft Division with aliases applied (NA -> IHS),
                      <Model> In/Out = tokens * price per token,  Cost = sum of those 12 row costs.
  * Token Costs   = list price per million tokens and the derived price per token.
  * Sum by Model  = SUM(tokens in) * price in + SUM(tokens out) * price out; Usage % = token share.
  * Sum by Division = SUMIF of per-row input cost + SUMIF of per-row output cost, per division.

Run:  python -m scripts.google_gemini [--raw PATH] [--output PATH]
"""
from __future__ import annotations

import argparse
import logging
from dataclasses import dataclass
from pathlib import Path
from typing import Mapping, Sequence

import pandas as pd
from openpyxl.utils import get_column_letter

from scripts import config
from scripts.excel_io import COMMA_0DP, CURRENCY_2DP, CURRENCY_6DP, SheetSpec, to_python, write_workbook
from scripts.excel_math import excel_divide, excel_multiply, excel_sum, safe_divide
from scripts.logging_setup import configure_logging

log = logging.getLogger(__name__)

EMAIL_COLUMN = "user_email"
DATE_COLUMN = "activity_date"
DRAFT_DIVISION_COLUMN = "Draft Division"
DIVISION_COLUMN = "Division"

USAGE_COLUMN_WIDTHS = (
    ("A", 59.9), ("B", 14.0), ("C", 20.8), ("D", 21.9), ("E", 19.6), ("F", 20.7), ("G", 21.3),
    ("H", 22.4), ("I", 22.6), ("J", 23.8), ("K", 20.8), ("L", 21.9), ("M", 24.4), ("N", 25.6),
    ("O", 20.8), ("Q", 11.0), ("R", 10.7), ("S", 11.0), ("T", 10.7), ("W", 11.2), ("X", 11.1),
    ("Y", 12.6), ("Z", 9.4), ("AA", 10.9), ("AB", 13.0), ("AC", 14.4),
)
TOKEN_COSTS_COLUMN_WIDTHS = (
    ("A", 6.4), ("B", 14.4), ("C", 13.2), ("D", 12.8), ("E", 10.7), ("G", 13.4), ("H", 16.2),
)


@dataclass(frozen=True)
class Model:
    label: str
    tokens_in: str
    tokens_out: str
    price_in: float  # $ per token
    price_out: float  # $ per token


# --------------------------------------------------------------------------- #
# Configuration -> domain objects
# --------------------------------------------------------------------------- #
def price_per_token(price_per_million: float) -> float:
    return excel_divide(price_per_million, config.TOKENS_PER_MILLION)


def build_models(
    model_specs: Sequence[tuple[str, str, str]],
    prices_per_million: Mapping[str, tuple[float, float]],
) -> tuple[Model, ...]:
    return tuple(
        Model(
            label=label,
            tokens_in=f"total_{stem}_tokens_in",
            tokens_out=f"total_{stem}_tokens_out",
            price_in=price_per_token(prices_per_million[price_key][0]),
            price_out=price_per_token(prices_per_million[price_key][1]),
        )
        for label, stem, price_key in model_specs
    )


# --------------------------------------------------------------------------- #
# Loading and enrichment
# --------------------------------------------------------------------------- #
def load_usage(path: Path, models: Sequence[Model]) -> pd.DataFrame:
    usage = pd.read_csv(path, keep_default_na=False, dtype={EMAIL_COLUMN: str})
    required = {EMAIL_COLUMN, DATE_COLUMN, *(c for m in models for c in (m.tokens_in, m.tokens_out))}
    missing = sorted(required - set(usage.columns))
    if missing:
        raise ValueError(f"{path.name} is missing columns: {missing}")
    return usage.assign(**{DATE_COLUMN: pd.to_datetime(usage[DATE_COLUMN], format=config.GEMINI_DATE_FORMAT)})


def draft_division(email: str) -> str:
    _, at, domain = email.strip().partition("@")
    return domain.split(".")[0].upper() if at else ""


def division_of(email: str, aliases: Mapping[str, str]) -> str:
    draft = draft_division(email)
    return aliases.get(draft, draft)


def with_division(usage: pd.DataFrame, aliases: Mapping[str, str]) -> pd.DataFrame:
    drafts = usage[EMAIL_COLUMN].map(draft_division)
    return usage.assign(**{
        DRAFT_DIVISION_COLUMN: drafts,
        DIVISION_COLUMN: drafts.map(lambda d: aliases.get(d, d)),
    })


# --------------------------------------------------------------------------- #
# Calculations
# --------------------------------------------------------------------------- #
def token_total(usage: pd.DataFrame, column: str) -> int:
    return int(sum(usage[column].tolist()))


def model_tokens(usage: pd.DataFrame, model: Model) -> int:
    return token_total(usage, model.tokens_in) + token_total(usage, model.tokens_out)


def model_spend(usage: pd.DataFrame, model: Model) -> float:
    return (excel_multiply(token_total(usage, model.tokens_in), model.price_in)
            + excel_multiply(token_total(usage, model.tokens_out), model.price_out))


def row_costs(usage: pd.DataFrame, column: str, price: float) -> list[float]:
    return [excel_multiply(tokens, price) for tokens in usage[column].tolist()]


def cost_columns(usage: pd.DataFrame, models: Sequence[Model]) -> tuple[list[float], ...]:
    """Per-row cost for every model and direction: Flash In, Flash Out, Pro In, ..."""
    return tuple(
        row_costs(usage, column, price)
        for m in models
        for column, price in ((m.tokens_in, m.price_in), (m.tokens_out, m.price_out))
    )


def division_spend(usage: pd.DataFrame, division: str, model: Model) -> float:
    rows = usage[usage[DIVISION_COLUMN] == division]
    return (excel_sum(row_costs(rows, model.tokens_in, model.price_in))
            + excel_sum(row_costs(rows, model.tokens_out, model.price_out)))


def unlisted_divisions(usage: pd.DataFrame, divisions: Sequence[str], models: Sequence[Model]) -> dict[str, float]:
    """Divisions present in the data but absent from the configured list, with their spend."""
    extra = sorted(set(usage[DIVISION_COLUMN]) - set(divisions))
    return {d: excel_sum(division_spend(usage, d, m) for m in models) for d in extra}


# --------------------------------------------------------------------------- #
# Sheets
# --------------------------------------------------------------------------- #
def usage_report_sheet(usage: pd.DataFrame, raw_columns: Sequence[str], models: Sequence[Model]) -> SheetSpec:
    costs = cost_columns(usage, models)
    raw_rows = usage[list(raw_columns)].itertuples(index=False, name=None)
    rows = tuple(
        (*(to_python(v) for v in raw), draft, division or None, excel_sum(row_cost), *row_cost)
        for raw, draft, division, row_cost in zip(
            raw_rows, usage[DRAFT_DIVISION_COLUMN], usage[DIVISION_COLUMN], zip(*costs),
        )
    )
    cost_labels = tuple(f"{m.label} {direction}" for m in models for direction in ("In", "Out"))
    header = (*raw_columns, DRAFT_DIVISION_COLUMN, DIVISION_COLUMN, "Cost", *cost_labels)
    last_row = len(rows) + 1
    date_col = get_column_letter(raw_columns.index(DATE_COLUMN) + 1)
    cost_col = get_column_letter(len(raw_columns) + 3)
    first_model_col = get_column_letter(len(raw_columns) + 4)
    return SheetSpec(
        title=config.GEMINI_USAGE_SHEET,
        header=header,
        rows=rows,
        table_name=config.GEMINI_USAGE_TABLE,
        number_formats=(
            (f"{date_col}2:{date_col}{last_row}", "mm-dd-yy"),
            (f"{cost_col}2:{cost_col}{last_row}", CURRENCY_2DP),
            (f"{first_model_col}2:{get_column_letter(len(header))}{last_row}", CURRENCY_6DP),
        ),
        column_widths=USAGE_COLUMN_WIDTHS,
    )


def token_costs_sheet(prices_per_million: Mapping[str, tuple[float, float]]) -> SheetSpec:
    names = tuple(prices_per_million)
    inputs = tuple(prices_per_million[n][0] for n in names)
    outputs = tuple(prices_per_million[n][1] for n in names)
    last_col = get_column_letter(len(names) + 1)
    return SheetSpec(
        title="Token Costs",
        header=(None, *names, None, config.TOKENS_PER_MILLION),
        rows=(
            ("Input", *inputs),
            ("Output", *outputs),
            (),
            ("Cost Per Token",),
            ("Input", *map(price_per_token, inputs)),
            ("Output", *map(price_per_token, outputs)),
        ),
        number_formats=((f"B2:{last_col}3", CURRENCY_2DP), (f"B6:{last_col}7", CURRENCY_6DP)),
        column_widths=TOKEN_COSTS_COLUMN_WIDTHS,
    )


def sum_by_model_sheet(usage: pd.DataFrame, models: Sequence[Model]) -> SheetSpec:
    spends = [model_spend(usage, m) for m in models]
    tokens = [model_tokens(usage, m) for m in models]
    total_tokens = sum(tokens)
    usage_share = [safe_divide(t, total_tokens) for t in tokens]
    body = tuple(zip((m.label for m in models), spends, usage_share, tokens))
    first, last = 2, len(models) + 1
    total_row = last + 2
    return SheetSpec(
        title="Sum by Model",
        header=("Model", "Spend", "Usage %", "Calculation"),
        rows=(*body, (None,) * 4, (None, excel_sum(spends), excel_sum(usage_share), total_tokens)),
        number_formats=(
            (f"B{first}:B{last}", CURRENCY_6DP),
            (f"B{total_row}", CURRENCY_2DP),
            (f"D{first}:D{total_row}", COMMA_0DP),
        ),
        column_widths=(("B", 18.0), ("D", 15.7)),
    )


def sum_by_division_sheet(usage: pd.DataFrame, models: Sequence[Model], divisions: Sequence[str]) -> SheetSpec:
    rows = tuple((d, *(division_spend(usage, d, m) for m in models)) for d in divisions)
    last_col = get_column_letter(len(models) + 1)
    return SheetSpec(
        title="Sum by Division",
        header=("Division", *(m.label for m in models)),
        rows=rows,
        table_name="Table1",
        table_style="TableStyleMedium4",
        number_formats=((f"B2:{last_col}{len(rows) + 1}", CURRENCY_6DP),),
        column_widths=(("A", 20.8), ("B", 11.7), ("C", 10.7), ("D", 11.7), ("F", 7.6), ("G", 11.1)),
    )


def build_gemini(raw_path: Path = config.GEMINI_RAW_FILE, output_path: Path = config.GEMINI_OUTPUT_FILE) -> Path:
    models = build_models(config.GEMINI_MODELS, config.GEMINI_PRICES_PER_MILLION)
    raw = load_usage(raw_path, models)
    usage = with_division(raw, config.GEMINI_DIVISION_ALIASES)
    log.info("Gemini: %d usage rows from %s", len(usage), raw_path.name)

    for division, spend in unlisted_divisions(usage, config.GEMINI_DIVISIONS, models).items():
        log.warning("Gemini: division %r ($%.6f) is not in GEMINI_DIVISIONS and is left out of "
                    "'Sum by Division'", division, spend)

    sheets = (
        usage_report_sheet(usage, tuple(raw.columns), models),
        token_costs_sheet(config.GEMINI_PRICES_PER_MILLION),
        sum_by_model_sheet(usage, models),
        sum_by_division_sheet(usage, models, config.GEMINI_DIVISIONS),
    )
    path = write_workbook(output_path, sheets)
    log.info("Gemini: wrote %s", path)
    return path


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--raw", type=Path, default=config.GEMINI_RAW_FILE)
    parser.add_argument("--output", type=Path, default=config.GEMINI_OUTPUT_FILE)
    args = parser.parse_args(argv)
    configure_logging()
    build_gemini(args.raw, args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
