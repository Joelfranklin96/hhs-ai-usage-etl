from __future__ import annotations

import math
from datetime import datetime
from zoneinfo import ZoneInfo

import openpyxl
import pandas as pd
import pytest

from scripts import config
from scripts.anthropic_claude import build_claude, order_users, to_local_date, to_local_datetime
from scripts.excel_io import SheetSpec, write_workbook
from scripts.excel_math import excel_multiply, excel_sum
from scripts.google_gemini import build_gemini, division_of, draft_division
from scripts.logging_setup import prune_logs, run_log_path
from scripts.validate import compare_workbooks


# --------------------------------------------------------------------------- #
# Unit tests
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize(("email", "expected"), [
    ("patrick.welsh@cms.hhs.gov", "CMS"),
    ("Matthew.Avis@fda.gov", "FDA"),
    ("someone@hhs.gov", "HHS"),
    ("svc@hhs-prod-iac-core-0.iam.gserviceaccount.com", "HHS-PROD-IAC-CORE-0"),
    ("user@na.ihs.gov", "NA"),
    ("UNIDENTIFIED_USER", ""),
    ("8c858f771443fc3a63eda5198b6deaa5", ""),
])
def test_draft_division(email, expected):
    assert draft_division(email) == expected


def test_division_applies_aliases():
    assert division_of("user@na.ihs.gov", config.GEMINI_DIVISION_ALIASES) == "IHS"


def test_excel_sum_is_left_to_right():
    values = [1e16, 1.0, -1e16]
    assert excel_sum(values) == 0.0
    assert math.fsum(values) == 1.0


def test_excel_multiply_rounds_through_extended_precision():
    assert 4113 * 2.5e-06 == 0.010282500000000002
    assert excel_multiply(4113, 2.5e-06) == 0.0102825
    assert excel_multiply(115, 3e-07) == 115 * 3e-07


def test_order_users_puts_shared_ids_first_and_keeps_raw_order():
    users = pd.DataFrame({"Organization": ["NIH", "HHS", "CDC", "ACF", "NIH"],
                          "User ID": ["a", "b", "c", "b", "d"]})
    assert order_users(users)["User ID"].tolist() == ["b", "b", "a", "c", "d"]


def test_timestamps_convert_to_local_time():
    tz = ZoneInfo("America/New_York")
    assert str(to_local_datetime("2026-12-01T15:27:27Z", tz)) == "2026-12-01 10:27:27"
    assert str(to_local_date("2026-09-02T00:00:00Z", tz)) == "2026-09-01 00:00:00"


def test_prune_logs_keeps_the_newest_run_logs(tmp_path):
    names = [run_log_path(tmp_path, datetime(2026, 12, day, 9)).name for day in range(1, 13)]
    for name in names:
        (tmp_path / name).touch()
    (tmp_path / "other.log").touch()
    prune_logs(tmp_path, keep=9)
    assert sorted(p.name for p in tmp_path.iterdir()) == sorted([*names[-9:], "other.log"])


def test_write_workbook_keeps_full_precision_and_empty_strings(tmp_path):
    path = write_workbook(tmp_path / "t.xlsx", [SheetSpec("S", ("a", "b"), (("", 0.1 + 0.2),))])
    ws = openpyxl.load_workbook(path)["S"]
    assert ws["A2"].value == ""
    assert ws["B2"].value == 0.1 + 0.2


# --------------------------------------------------------------------------- #
# End-to-end: outputs must equal the reference workbooks exactly
# --------------------------------------------------------------------------- #
def _target(name):
    return next(t for t in config.VALIDATION_TARGETS if t[0] == name)


@pytest.mark.skipif(not config.GEMINI_REFERENCE_FILE.exists(), reason="reference workbook missing")
def test_gemini_matches_reference(tmp_path):
    name, _, reference, sheets = _target("google")
    output = build_gemini(output_path=tmp_path / "gemini.xlsx")
    result = compare_workbooks(name, output, reference, sheets)
    assert result.passed, [(s.sheet, s.diffs[:5], s.table_issues) for s in result.sheets]
    assert openpyxl.load_workbook(output, read_only=True).sheetnames == list(sheets)


@pytest.mark.skipif(not config.CLAUDE_REFERENCE_FILE.exists(), reason="reference workbook missing")
def test_claude_matches_reference(tmp_path):
    name, _, reference, sheets = _target("anthropic")
    output = build_claude(output_path=tmp_path / "claude.xlsx")
    result = compare_workbooks(name, output, reference, sheets)
    assert result.passed, [(s.sheet, s.diffs[:5], s.table_issues) for s in result.sheets]


@pytest.mark.skipif(not config.GEMINI_REFERENCE_FILE.exists(), reason="reference workbook missing")
def test_validator_detects_a_small_change(tmp_path):
    name, _, reference, sheets = _target("google")
    output = build_gemini(output_path=tmp_path / "gemini.xlsx")
    wb = openpyxl.load_workbook(output)
    cell = wb["Sum by Model"]["B2"]
    cell.value = cell.value + 1e-9
    tampered = tmp_path / "tampered.xlsx"
    wb.save(tampered)
    result = compare_workbooks(name, tampered, reference, sheets)
    assert not result.passed
