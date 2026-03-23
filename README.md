# WWR Cash Flow Automation v2

Prior workpaper + Quicken export + balances → new workpaper.

## Setup

1. Copy data folders from the original project (`Quicken-Excel WWR Automation`) into this project:
   - `01 - Template/` — place `v1 - January (Formatted).xlsx` as the starting workpaper
   - `02 - Quicken Monthly Exports/` — Quicken .xlsx exports
   - `03 - Month-End Balances/` — `BALANCES AT MONTH END.xlsx`
   - `04 - Answer Key (Jenna Workpapers)/` — v1, v2, v3 for validation
   - `05 - Category Mapping/` — `Category Mapping - Quicken to Excel.xlsx`

2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## CLI

```bash
python -m wwr_app.main \
  --prior "01 - Template/v1 - January (Formatted).xlsx" \
  --quicken "02 - Quicken Monthly Exports/February 2025.xlsx" \
  --balances "03 - Month-End Balances/BALANCES AT MONTH END.xlsx" \
  --output "outputs/2025 Cash Flow - February.xlsx" \
  [--mapping "05 - Category Mapping/Category Mapping - Quicken to Excel.xlsx"] \
  [--answer-key "04 - Answer Key (Jenna Workpapers)/v2 - February.xlsx"] \
  [--no-format]
```

## Web UI

```bash
python -m wwr_app.app
# or
uvicorn wwr_app.app:app --host 127.0.0.1 --port 5050 --reload
```

Open http://127.0.0.1:5050

## Tests

```bash
python3 tests/test_january.py   # Jan → Feb (uses v1 as prior)
python3 tests/test_march.py    # Feb → Mar (uses test_february_output.xlsx as prior)
# or with pytest: pytest tests/ -v
```

Tests require the data folders to be populated. Run `test_january.py` first to generate `test_february_output.xlsx`, then run `test_march.py` for the Feb→Mar pipeline.

**Important: Projections are preserved.** The script only writes to the current month's column. When you upload a prior workpaper (including one with manually fixed projections in rows 28, 32, etc.), those projections are copied through unchanged. If projections reverted, the most likely cause is: (a) re-running a test that overwrites the output, or (b) uploading a different file as prior (the last upload wins).
