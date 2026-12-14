"""Paths and business rules for every vendor pipeline.

Edit this file when prices, division lists or file names change; the pipeline
modules contain no hard-coded business values.
"""
from __future__ import annotations

from pathlib import Path
from types import MappingProxyType

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = PROJECT_ROOT / "data"
RAW_DIR = DATA_DIR / "raw"
OUTPUT_DIR = DATA_DIR / "output"
REFERENCE_DIR = DATA_DIR / "reference"
LOG_DIR = PROJECT_ROOT / "logs"
LOG_FILE_PREFIX = "pipeline_"
LOG_FILES_TO_KEEP = 10

TOKENS_PER_MILLION = 1_000_000

# --------------------------------------------------------------------------- #
# Google Gemini
# --------------------------------------------------------------------------- #
GEMINI_RAW_FILE = RAW_DIR / "google" / "_HHS Gemini Pilot Usage Report_Untitled Page_Table.csv"
GEMINI_OUTPUT_FILE = OUTPUT_DIR / "google" / "gemini_output.xlsx"
GEMINI_REFERENCE_FILE = REFERENCE_DIR / "google" / "gemini_reference.xlsx"
GEMINI_USAGE_SHEET = "_HHS Gemini Pilot Usage Report_"
GEMINI_USAGE_TABLE = "Gemini_True"
GEMINI_DATE_FORMAT = "%b %d, %Y"  # activity_date in the raw CSV, e.g. "Dec 7, 2026"

# List price in $ per million tokens: (input, output). Mirrors the 'Token Costs' sheet.
GEMINI_PRICES_PER_MILLION = MappingProxyType({
    "Gemini 4 Carbon": (4, 20),
    "Gemini 4 Argon": (4, 20),
    "Gemini 4 Neon": (3, 15),
    "3.8 Flash": (0.3, 2.5),
    "3.6 Flash": (0.3, 2.5),
    "3.1 Pro Preview": (1.25, 10),
    "Gemini 4 Hydrogen": (1.5, 7.5),
})

# (report label, token column stem in the raw CSV, price key) in report order.
GEMINI_MODELS = (
    ("Flash", "flash", "3.8 Flash"),
    ("Pro", "pro", "3.1 Pro Preview"),
    ("Argon", "argon", "Gemini 4 Argon"),
    ("Carbon", "carbon", "Gemini 4 Carbon"),
    ("Neon", "neon", "Gemini 4 Neon"),
    ("Hydrogen", "hydrogen", "Gemini 4 Hydrogen"),
)

# Draft division (first label of the e-mail domain, upper-cased) -> division.
GEMINI_DIVISION_ALIASES = MappingProxyType({"NA": "IHS"})

# Rows of 'Sum by Division', in order. "" collects users without an e-mail domain.
# Divisions with usage that are missing here are logged as warnings, not reported.
GEMINI_DIVISIONS = (
    "", "ACF", "ACL", "AHRQ", "CDC", "CMS", "FDA", "FOH", "HHS",
    "HHS-PROD-IAC-CORE-0", "HRSA", "IHS", "NIH", "OIG", "PSC", "SAMHSA",
)

# --------------------------------------------------------------------------- #
# Anthropic Claude
# --------------------------------------------------------------------------- #
CLAUDE_RAW_FILE = RAW_DIR / "anthropic" / "HHS_Claude_Analytics_Cost_Report.xlsx"
CLAUDE_OUTPUT_FILE = OUTPUT_DIR / "anthropic" / "claude_output.xlsx"
CLAUDE_REFERENCE_FILE = REFERENCE_DIR / "anthropic" / "claude_reference.xlsx"

CLAUDE_REPORT_SHEET = "Cost Report"
CLAUDE_USER_TABLE = "User_data"
CLAUDE_COST_BY_DIV_TABLE = "Cost_by_Div"
CLAUDE_DIV_BY_MODEL_TABLE = "Div_by_Model"

CLAUDE_EXPORT_INFO_SHEET = "ARPA-H export_info"
CLAUDE_EXPORT_INFO_FIELDS = (
    "exported_at", "scope", "tenant_id", "org_id", "org_name", "window", "from", "to",
)
CLAUDE_LOCAL_TIMEZONE = "America/New_York"

# (raw sheet prefix, division label) whose '<prefix> by_model' sheets feed Model_Div.
# Organizations missing here are logged as warnings, not reported.
CLAUDE_MODEL_DIV_ORGS = (
    ("ARPA-H", "ARPA-H"),
    ("HHS-Dept", "HHS"),
    ("HRSA", "HRSA"),
    ("OIG", "OIG"),
    ("CDC", "CDC"),
    ("IHS", "IHS"),
    ("FDA", "FDA"),
    ("NIH", "NIH"),
    ("CMS", "CMS"),
)
CLAUDE_TOKEN_COLUMNS = (
    "input_tokens", "cache_read_tokens", "cache_write_5m_tokens",
    "cache_write_1h_tokens", "output_tokens",
)

# --------------------------------------------------------------------------- #
# Validation: (name, output file, reference file, sheets that must match)
# --------------------------------------------------------------------------- #
VALIDATION_TARGETS = (
    ("google", GEMINI_OUTPUT_FILE, GEMINI_REFERENCE_FILE, (
        GEMINI_USAGE_SHEET, "Token Costs", "Sum by Model", "Sum by Division",
    )),
    ("anthropic", CLAUDE_OUTPUT_FILE, CLAUDE_REFERENCE_FILE, (
        "export_info", "User_data", "Cost_by_Div", "Div_by_Model", "Model_Div", "Brian Calculation",
    )),
)
