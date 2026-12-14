# HHS AI usage data pipeline

Python scripts that turn raw vendor usage exports into the Excel workbooks uploaded to Power BI.

| Vendor | Raw input (`data/raw/`) | Output (`data/output/`) |
| --- | --- | --- |
| Google Gemini | `google/_HHS Gemini Pilot Usage Report_Untitled Page_Table.csv` | `google/gemini_output.xlsx` |
| Anthropic Claude | `anthropic/HHS_Claude_Analytics_Cost_Report.xlsx` | `anthropic/claude_output.xlsx` |

The scripts read **only the raw files** plus the business rules in `scripts/config.py`.
The files in `data/reference/` are never used to build outputs; they exist only to check
that the scripts reproduce the hand-built workbooks exactly.

## Setup (once per machine)

Requires **Python 3.11**. Package versions are pinned in `requirements.txt` because the
outputs must match Excel bit for bit; re-run validation after upgrading any package.

```powershell
python -m venv D:\venvs\ai_data_venv
D:\venvs\ai_data_venv\Scripts\python.exe -m pip install -r requirements.txt
```

The venv can live anywhere (`D:\venvs\ai_data_venv` is just this laptop's location).
No paths in the code need editing: everything in `scripts/config.py` is relative to the
project folder.

### Moving to another machine

1. Copy the code (e.g. through a git repository). `.gitignore` keeps everything under
   `data/` and `logs/` out of git, because the vendor files contain staff e-mail addresses;
   only the empty folders (`.gitkeep`) are kept.
2. Transfer the data files separately through an approved channel: `data/raw/` to build,
   plus `data/reference/` if you want to validate.
3. Create the venv and install `requirements.txt` as above.
4. Run `python -m scripts.run_all`. If every sheet shows `PASS`, the new machine produces
   identical outputs.

All commands below are run from the project folder with the venv active:

```powershell
cd d:\1_emerjence_work\04_HHS\18_ai_data
D:\venvs\ai_data_venv\Scripts\Activate.ps1
```

(Without activating, replace `python` with `D:\venvs\ai_data_venv\Scripts\python.exe`.)

## Monthly run with new raw data (no reference files)

1. Copy the new vendor files into `data/raw/google/` and `data/raw/anthropic/` using the
   file names above (or point `GEMINI_RAW_FILE` / `CLAUDE_RAW_FILE` in `scripts/config.py`
   at the new names).
2. Generate the outputs:

```powershell
# Both workbooks
python -m scripts.run_all --skip-validation

# Only gemini_output.xlsx
python -m scripts.google_gemini

# Only claude_output.xlsx
python -m scripts.anthropic_claude
```

Each builder also accepts explicit paths, which leaves the configured files untouched:

```powershell
python -m scripts.google_gemini --raw "D:\downloads\gemini_jan.csv" --output "D:\out\gemini_output.xlsx"
python -m scripts.anthropic_claude --raw "D:\downloads\claude_jan.xlsx" --output "D:\out\claude_output.xlsx"
```

3. Read the console output (also saved in `logs/`). **Warnings matter**: they report usage
   that was left out because a division or organization is not listed in `scripts/config.py`
   (see "When the raw data changes" below).

## Validation (only when reference files exist)

```powershell
# Build both workbooks, then compare them cell by cell with data/reference/
python -m scripts.run_all

# Compare existing outputs without rebuilding
python -m scripts.validate
python -m scripts.validate --max-diffs 50     # print more differences per sheet
python -m scripts.validate --rel-tol 1e-12    # allow tiny numeric differences (default: exact)

# Unit + end-to-end tests (end-to-end tests are skipped if reference files are missing)
python -m pytest
```

Validation exits with code 1 if any sheet differs, and lists the differing cells.

## Output workbooks

### gemini_output.xlsx

| Sheet | How it is built |
| --- | --- |
| `_HHS Gemini Pilot Usage Report_` | Raw CSV rows (table `Gemini_True`), dates parsed, plus: **Draft Division** = first label of the e-mail domain upper-cased (`x@cms.hhs.gov` -> `CMS`, no domain -> empty); **Division** = Draft Division with aliases (`NA` -> `IHS`); **\<Model\> In / Out** = tokens x price per token; **Cost** = sum of the 12 model costs. |
| `Token Costs` | List price per million tokens for each model and the price per token (price / 1,000,000). |
| `Sum by Model` | Per model: Spend = total tokens in x input price + total tokens out x output price; Usage % = share of all tokens; Calculation = token count. Totals row at the bottom. |
| `Sum by Division` | Per division and model: sum of the input costs + sum of the output costs (table `Table1`). |

### claude_output.xlsx

| Sheet | How it is built |
| --- | --- |
| `export_info` | The raw `ARPA-H export_info` key/value sheet as one row; timestamps converted from UTC to America/New_York. |
| `User_data` | Raw `User_data` table from the `Cost Report` sheet. Users whose User ID appears more than once come first, then the rest, each group in raw order. |
| `Cost_by_Div` | Raw `Cost_by_Div` table, unchanged. |
| `Div_by_Model` | Raw `Div_by_Model` table, unchanged (includes the Total row). |
| `Model_Div` | The `<org> by_model` sheets of the organizations listed in config, stacked, tagged with Division and org id, sorted by model then division; Spend looked up from `Div_by_Model`. |
| `Brian Calculation` | Per model: Spend, Usage % (token share) and total tokens. |

All outputs contain **values, not formulas**. Arithmetic follows Excel's exact behavior
(left-to-right sums, Excel's multiplication rounding, 17-digit number storage), so the
numbers are identical to what the original Excel formulas produce.

## When the raw data changes

Everything that is a business decision lives in `scripts/config.py`:

| Setting | What to change it for |
| --- | --- |
| `GEMINI_PRICES_PER_MILLION` | Gemini price changes or new models |
| `GEMINI_MODELS` | Which models appear, their order, and which price each uses |
| `GEMINI_DIVISION_ALIASES` | Domain labels that should map to another division (`NA` -> `IHS`) |
| `GEMINI_DIVISIONS` | Rows of `Sum by Division`. A division with usage that is not listed is **left out and logged as a warning** (currently `ARPA-H`). |
| `GEMINI_DATE_FORMAT` | If the CSV date format changes (currently `Dec 7, 2026`) |
| `CLAUDE_MODEL_DIV_ORGS` | Organizations whose `by_model` sheets feed `Model_Div` / `Brian Calculation`. Organizations with usage that are not listed are **left out and logged as a warning** (currently ACF, ACL, AHRQ, ASPR, SAMHSA). |
| `CLAUDE_EXPORT_INFO_SHEET`, `CLAUDE_LOCAL_TIMEZONE` | Source sheet and time zone for `export_info` |
| `*_RAW_FILE`, `*_OUTPUT_FILE` | File names and locations |

Notes on the Claude raw workbook: the `Cost Report` tables must contain calculated values,
i.e. the file must have been saved by Excel after its formulas were calculated. The script
stops with an error if it finds uncalculated cells.

## Project layout

```
data/
  raw/         vendor exports (input)
  output/      generated workbooks for Power BI
  reference/   hand-built workbooks, used only for validation
logs/          one log file per run (pipeline_YYYY-MM-DD_HHMMSS.log), newest 10 kept
scripts/
  config.py            paths and business rules
  google_gemini.py     builds gemini_output.xlsx
  anthropic_claude.py  builds claude_output.xlsx
  validate.py          compares outputs with references
  run_all.py           builds everything, then validates
  excel_io.py          workbook reading/writing helpers
  excel_math.py        Excel-exact arithmetic
  logging_setup.py     console + per-run log file
tests/
  test_pipelines.py
requirements.txt       pinned package versions
pytest.ini
.gitignore             keeps data/ and logs/ out of git
```

OpenAI is not implemented yet.
