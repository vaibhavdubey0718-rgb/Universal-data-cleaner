# Universal Data Cleaner (Python + Pandas)

An automated Python tool built to clean messy CSV and Excel datasets of any size (tested on 51,000+ real-world rows) and generate formatted Excel summary reports in seconds.

## Key Features
- **Universal File Picker:** Select any `.csv` or `.xlsx` file via a simple desktop popup (`tkinter`).
- **Smart Column Detection:** Automatically separates numeric, date, and text columns without breaking IDs or ratings.
- **Automated Cleaning:** Trims extra spaces, removes exact & whitespace-disguised duplicates, and fills missing values (median for numbers, `Unknown` for text).
- **Date Standardization:** Detects mixed date formats and converts them cleanly to `YYYY-MM-DD`.
- **Encoding Protection:** Auto-handles `utf-8`, `cp1252`, and `latin1` encoding issues on messy datasets.
- **Formatted Excel Output:** Saves `<filename>_cleaned.xlsx` with two sheets: `Cleaned_Data` (auto-filtered, styled) and `Summary` (cleaning audit + numeric stats).

## Real-World Benchmark
- **Dataset:** Kaggle Superstore Orders (`51,290 rows × 21 columns`)
- **Processing Time:** `26.90 seconds`
- **Fixes Applied:** `102,580` dates standardized, `273` rows trimmed, zero errors.

## How to Run
```bash
pip install pandas openpyxl
python universal_cleaner.py
