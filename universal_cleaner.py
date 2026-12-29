"""Universal CSV/Excel Data Cleaner with tkinter file picker.

Select any CSV or Excel file to automatically:
- Handle CSV encodings (utf-8-sig -> utf-8 -> cp1252 -> latin1)
- Detect numeric, date, and text columns
- Trim extra spaces and remove duplicate rows
- Standardize date columns to YYYY-MM-DD
- Fill missing values (median for numbers, 'Unknown' for text/dates)
- Save a formatted Excel report named <original_filename>_cleaned.xlsx
  with Cleaned_Data and Summary sheets.
"""

from __future__ import annotations

import re
import sys
import time
import warnings
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

CSV_ENCODINGS = ("utf-8-sig", "utf-8", "cp1252", "latin1")
NUMERIC_DETECTION_THRESHOLD = 0.90  # >= 90% parseable non-empty values -> numeric column
DATE_DETECTION_THRESHOLD = 0.80     # >= 80% date-like & parseable -> date column
DATE_SAMPLE_SIZE = 500
MISSING_TEXT_FILL = "Unknown"

# Regex patterns for genuine date strings (excludes ratings like '4.1/5' or IDs like 'CA-2014-100006')
DATE_LIKE_RE = re.compile(
    r"^(?:"
    r"\d{4}[-/.]\d{1,2}[-/.]\d{1,2}(?:[T ]\d{1,2}:\d{2}(?::\d{2})?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?"
    r"|\d{1,2}[-/.]\d{1,2}[-/.]\d{4}(?: \d{1,2}:\d{2}(?::\d{2})?(?: ?[AaPp][Mm])?)?"
    r"|\d{1,2}[-/]\d{1,2}[-/]\d{2}(?: \d{1,2}:\d{2}(?::\d{2})?(?: ?[AaPp][Mm])?)?"
    r"|\d{1,2}[-/ ]\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\b[-/, ]+\d{2,4}"
    r"|\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\b\.? \d{1,2},? \d{2,4}"
    r")$",
    re.IGNORECASE,
)
DAY_MONTH_YEAR_RE = re.compile(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})")

HEADER_FILL = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
SECTION_FILL = PatternFill(fill_type="solid", start_color="D9E1F2", end_color="D9E1F2")
HEADER_FONT = Font(color="FFFFFF", bold=True)
SECTION_FONT = Font(color="1F4E78", bold=True, size=11)
TITLE_FONT = Font(color="1F4E78", bold=True, size=14)
BOLD_FONT = Font(bold=True)
INT_FORMAT = "#,##0"
FLOAT_FORMAT = "#,##0.00"


def pick_input_file() -> Path | None:
    """Open a native file-picker popup for selecting a CSV or Excel file."""
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        selected = filedialog.askopenfilename(
            title="Select a CSV or Excel file to clean",
            filetypes=[
                ("CSV and Excel files", "*.csv *.xlsx *.xls *.xlsm"),
                ("CSV files", "*.csv"),
                ("Excel files", "*.xlsx *.xls *.xlsm"),
                ("All files", "*.*"),
            ],
        )
    finally:
        root.destroy()

    return Path(selected) if selected else None


def load_table(file_path: Path) -> tuple[pd.DataFrame, str]:
    """Load CSV (with automatic encoding fallback) or first sheet of an Excel file.

    Returns (dataframe_of_strings, encoding_or_source_label).
    """
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        last_error: UnicodeDecodeError | None = None
        for encoding in CSV_ENCODINGS:
            try:
                df = pd.read_csv(
                    file_path,
                    dtype=str,
                    keep_default_na=False,
                    encoding=encoding,
                )
                return df, encoding
            except UnicodeDecodeError as exc:
                last_error = exc
        # latin1 decodes all byte sequences, so this is only a safety net.
        raise RuntimeError(f"Could not decode CSV file with {CSV_ENCODINGS}: {last_error}")

    if suffix in {".xlsx", ".xls", ".xlsm"}:
        df = pd.read_excel(file_path, dtype=str, keep_default_na=False)
        return df.fillna("").astype(str), "excel"
    raise ValueError(f"Unsupported file type: {file_path.suffix}")


def detect_dayfirst(sample: pd.Series) -> bool:
    """Infer whether slash/dash dates use day-first (DD/MM/YYYY) or month-first."""
    extracted = sample.str.extract(DAY_MONTH_YEAR_RE)
    if extracted.dropna().empty:
        return False
    first = pd.to_numeric(extracted[0], errors="coerce")
    second = pd.to_numeric(extracted[1], errors="coerce")
    if (first > 12).any():
        return True
    if (second > 12).any():
        return False
    return False


def try_parse_date_column(series: pd.Series) -> tuple[bool, pd.Series | None]:
    """Detect whether a non-numeric string column contains dates.

    If detected, returns (True, parsed_datetime_series); otherwise (False, None).
    """
    non_empty = series[series != ""]
    if non_empty.empty:
        return False, None

    sample = (
        non_empty.sample(DATE_SAMPLE_SIZE, random_state=0)
        if len(non_empty) > DATE_SAMPLE_SIZE
        else non_empty
    )

    date_like_ratio = sample.str.match(DATE_LIKE_RE).mean()
    if date_like_ratio < DATE_DETECTION_THRESHOLD:
        return False, None

    dayfirst = detect_dayfirst(sample)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        parsed_sample = pd.to_datetime(sample, format="mixed", dayfirst=dayfirst, errors="coerce")

    valid_sample = parsed_sample.dropna()
    if len(valid_sample) / len(sample) < DATE_DETECTION_THRESHOLD:
        return False, None

    median_year = int(valid_sample.dt.year.median())
    if not (1900 <= median_year <= 2100):
        return False, None

    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        parsed_full = pd.to_datetime(
            series.replace("", pd.NA), format="mixed", dayfirst=dayfirst, errors="coerce"
        )
    return True, parsed_full


def detect_column_type(series: pd.Series) -> tuple[str, bool]:
    """Detect whether a trimmed string column is numeric or text.

    Returns (kind, is_integer) where kind is 'numeric' or 'text'.
    """
    non_empty = series[series != ""]
    if non_empty.empty:
        return "text", False

    cleaned_num_str = non_empty.str.replace(",", "", regex=False)
    parsed = pd.to_numeric(cleaned_num_str, errors="coerce")
    valid_ratio = parsed.notna().mean()

    if valid_ratio >= NUMERIC_DETECTION_THRESHOLD:
        valid_values = parsed.dropna()
        is_int = bool(((valid_values % 1) == 0).all())
        return "numeric", is_int

    return "text", False


def style_header_row(ws, row: int, start_col: int, end_col: int) -> None:
    for col_idx in range(start_col, end_col + 1):
        cell = ws.cell(row=row, column=col_idx)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def set_fast_column_widths(ws, df: pd.DataFrame, max_width: int = 45, padding: int = 3) -> None:
    """Set Cleaned_Data column widths using fast vectorized pandas string lengths."""
    for col_idx, col_name in enumerate(df.columns, start=1):
        col_series = df[col_name]
        if col_series.empty:
            data_max = 0
        else:
            data_max = int(col_series.astype(str).str.len().max())
        width = min(max(len(str(col_name)), data_max) + padding, max_width)
        ws.column_dimensions[get_column_letter(col_idx)].width = max(width, 12)


def auto_fit_summary_columns(ws, padding: int = 3, max_width: int = 45) -> None:
    """Auto-fit column widths on the small Summary sheet."""
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=col_idx).value
            if value is not None:
                text = f"{value:,.2f}" if isinstance(value, float) else str(value)
                max_len = max(max_len, len(text))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(
            max(max_len + padding, 14), max_width
        )


def clean_dataframe(df_raw: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    """Trim spaces, remove duplicates, detect types, fill missing values, and gather stats."""
    original_rows = len(df_raw)
    df = df_raw.fillna("").astype(str).copy()

    # Clean column header names (strip and collapse extra spaces).
    df.columns = [
        " ".join(str(col).strip().split()) or f"column_{idx + 1}"
        for idx, col in enumerate(df.columns)
    ]

    # 1. Trim extra spaces in every cell (vectorized per column).
    trimmed_row_mask = pd.Series(False, index=df.index)
    trimmed_cells = 0
    for col in df.columns:
        raw_col = df[col]
        cleaned_col = raw_col.str.strip().str.replace(r"\s+", " ", regex=True)
        changed_non_empty = (raw_col != cleaned_col) & (cleaned_col != "")
        trimmed_cells += int(changed_non_empty.sum())
        trimmed_row_mask |= changed_non_empty
        df[col] = cleaned_col

    # 2. Remove duplicate rows after trimming so space-only differences match.
    duplicates_removed = int(df.duplicated().sum())
    df = df.drop_duplicates().copy()
    trimmed_kept = trimmed_row_mask.loc[df.index]

    # 3. Detect column types (numeric -> date -> text) and fill missing values.
    numeric_cols: list[str] = []
    date_cols: list[str] = []
    text_cols: list[str] = []
    numeric_stats: list[dict] = []
    missing_row_mask = pd.Series(False, index=df.index)
    total_missing_cells = 0
    date_values_standardized = 0

    for col in df.columns:
        col_kind, is_int = detect_column_type(df[col])

        if col_kind == "numeric":
            numeric_cols.append(col)
            num_series = pd.to_numeric(
                df[col].str.replace(",", "", regex=False).replace("", pd.NA),
                errors="coerce",
            )
            col_missing_mask = num_series.isna()
            col_missing_count = int(col_missing_mask.sum())
            missing_row_mask |= col_missing_mask
            total_missing_cells += col_missing_count

            median_val = float(num_series.median()) if num_series.notna().any() else 0.0
            if is_int:
                fill_val = int(round(median_val))
                df[col] = num_series.fillna(fill_val).round().astype("int64")
            else:
                df[col] = num_series.fillna(median_val).astype("float64")

            numeric_stats.append(
                {
                    "column": col,
                    "missing_filled": col_missing_count,
                    "count": int(len(df[col])),
                    "mean": round(float(df[col].mean()), 2),
                    "median": round(float(df[col].median()), 2),
                    "min": round(float(df[col].min()), 2),
                    "max": round(float(df[col].max()), 2),
                    "std": round(float(df[col].std(ddof=1)), 2) if len(df[col]) > 1 else 0.0,
                }
            )
            continue

        is_date, parsed_dates = try_parse_date_column(df[col])
        if is_date and parsed_dates is not None:
            date_cols.append(col)
            original_col = df[col]
            col_missing_mask = parsed_dates.isna()
            col_missing_count = int(col_missing_mask.sum())
            missing_row_mask |= col_missing_mask
            total_missing_cells += col_missing_count

            formatted = parsed_dates.dt.strftime("%Y-%m-%d").fillna(MISSING_TEXT_FILL)
            standardized_count = int(((~col_missing_mask) & (original_col != formatted)).sum())
            date_values_standardized += standardized_count
            df[col] = formatted
            continue

        text_cols.append(col)
        col_missing_mask = df[col] == ""
        col_missing_count = int(col_missing_mask.sum())
        missing_row_mask |= col_missing_mask
        total_missing_cells += col_missing_count
        df[col] = df[col].mask(col_missing_mask, MISSING_TEXT_FILL)

    rows_trimmed = int(trimmed_kept.sum())
    rows_missing_filled = int(missing_row_mask.sum())
    rows_modified = int((trimmed_kept | missing_row_mask).sum())

    metrics = {
        "original_rows": original_rows,
        "cleaned_rows": len(df),
        "duplicates_removed": duplicates_removed,
        "rows_trimmed": rows_trimmed,
        "trimmed_cells": trimmed_cells,
        "rows_missing_filled": rows_missing_filled,
        "missing_cells_filled": total_missing_cells,
        "date_values_standardized": date_values_standardized,
        "total_rows_fixed": duplicates_removed + rows_modified,
        "numeric_cols": numeric_cols,
        "date_cols": date_cols,
        "text_cols": text_cols,
        "numeric_stats": numeric_stats,
    }
    return df, metrics


def save_excel_report(
    df: pd.DataFrame,
    metrics: dict,
    input_path: Path,
    output_path: Path,
    elapsed_seconds: float,
) -> None:
    """Write Cleaned_Data and Summary sheets to an Excel workbook."""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # Sheet 1: Cleaned_Data
        df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        ws_data = writer.sheets["Cleaned_Data"]
        style_header_row(ws_data, row=1, start_col=1, end_col=len(df.columns))
        ws_data.freeze_panes = "A2"
        ws_data.auto_filter.ref = ws_data.dimensions
        set_fast_column_widths(ws_data, df)

        # Apply number formatting column-by-column cleanly.
        for col_idx, col_name in enumerate(df.columns, start=1):
            col_letter = get_column_letter(col_idx)
            if pd.api.types.is_integer_dtype(df[col_name]):
                fmt = INT_FORMAT
            elif pd.api.types.is_float_dtype(df[col_name]):
                fmt = FLOAT_FORMAT
            else:
                continue
            ws_data.column_dimensions[col_letter].number_format = fmt
            # For moderately sized sheets, format cells explicitly so all viewers honor it.
            if len(df) <= 5000:
                for (cell,) in ws_data.iter_rows(
                    min_row=2, max_row=len(df) + 1, min_col=col_idx, max_col=col_idx
                ):
                    cell.number_format = fmt

        # Sheet 2: Summary
        ws_summary = writer.book.create_sheet(title="Summary")
        ws_summary["A1"] = "Universal Data Cleaning Summary"
        ws_summary["A1"].font = TITLE_FONT

        # Overview section
        ws_summary["A3"] = "Cleaning Overview"
        ws_summary["A3"].font = SECTION_FONT
        ws_summary["A3"].fill = SECTION_FILL
        ws_summary["B3"].fill = SECTION_FILL

        overview_rows = [
            ("Input File", input_path.name, None),
            ("Input Encoding", metrics["encoding"], None),
            ("Output File", output_path.name, None),
            ("Load & Clean Time (seconds)", round(elapsed_seconds, 2), FLOAT_FORMAT),
            ("Original Rows", metrics["original_rows"], INT_FORMAT),
            ("Cleaned Rows Saved", metrics["cleaned_rows"], INT_FORMAT),
            ("Duplicate Rows Removed", metrics["duplicates_removed"], INT_FORMAT),
            ("Rows with Extra Spaces Trimmed", metrics["rows_trimmed"], INT_FORMAT),
            ("Cells Trimmed (Extra Spaces)", metrics["trimmed_cells"], INT_FORMAT),
            ("Date Values Standardized (YYYY-MM-DD)", metrics["date_values_standardized"], INT_FORMAT),
            ("Rows with Missing Values Fixed", metrics["rows_missing_filled"], INT_FORMAT),
            ("Missing Values Filled (Cells)", metrics["missing_cells_filled"], INT_FORMAT),
            ("Total Rows Fixed (Removed or Modified)", metrics["total_rows_fixed"], INT_FORMAT),
            ("Detected Numeric Columns", ", ".join(metrics["numeric_cols"]) or "None", None),
            ("Detected Date Columns", ", ".join(metrics["date_cols"]) or "None", None),
            ("Detected Text Columns", ", ".join(metrics["text_cols"]) or "None", None),
        ]

        row_cursor = 4
        for label, value, num_fmt in overview_rows:
            label_cell = ws_summary.cell(row=row_cursor, column=1, value=label)
            label_cell.font = BOLD_FONT
            val_cell = ws_summary.cell(row=row_cursor, column=2, value=value)
            if num_fmt:
                val_cell.number_format = num_fmt
            row_cursor += 1

        # Numeric column statistics section
        stats_section_row = row_cursor + 1
        ws_summary.cell(
            row=stats_section_row, column=1, value="Numeric Column Statistics"
        ).font = SECTION_FONT
        stat_headers = ["Column", "Missing Filled", "Count", "Mean", "Median", "Min", "Max", "Std Dev"]
        for col_idx in range(1, len(stat_headers) + 1):
            ws_summary.cell(row=stats_section_row, column=col_idx).fill = SECTION_FILL

        stats_header_row = stats_section_row + 1
        for col_idx, header in enumerate(stat_headers, start=1):
            ws_summary.cell(row=stats_header_row, column=col_idx, value=header)
        style_header_row(ws_summary, row=stats_header_row, start_col=1, end_col=len(stat_headers))

        row_cursor = stats_header_row + 1
        if metrics["numeric_stats"]:
            for stat in metrics["numeric_stats"]:
                ws_summary.cell(row=row_cursor, column=1, value=stat["column"])
                c_miss = ws_summary.cell(row=row_cursor, column=2, value=stat["missing_filled"])
                c_miss.number_format = INT_FORMAT
                c_cnt = ws_summary.cell(row=row_cursor, column=3, value=stat["count"])
                c_cnt.number_format = INT_FORMAT
                for offset, key in enumerate(("mean", "median", "min", "max", "std"), start=4):
                    cell = ws_summary.cell(row=row_cursor, column=offset, value=stat[key])
                    cell.number_format = FLOAT_FORMAT
                row_cursor += 1
        else:
            ws_summary.cell(row=row_cursor, column=1, value="No numeric columns detected.")

        ws_summary.freeze_panes = "A2"
        auto_fit_summary_columns(ws_summary)


def run_cleaner(input_path: Path, show_popup: bool = True) -> Path:
    start_time = time.perf_counter()
    output_path = input_path.parent / f"{input_path.stem}_cleaned.xlsx"

    print(f"Loading: {input_path}")
    df_raw, encoding_used = load_table(input_path)
    df_clean, metrics = clean_dataframe(df_raw)
    metrics["encoding"] = encoding_used
    elapsed_before_save = time.perf_counter() - start_time
    save_excel_report(df_clean, metrics, input_path, output_path, elapsed_before_save)
    total_elapsed = time.perf_counter() - start_time

    summary_text = (
        f"Cleaning complete in {total_elapsed:.2f}s!\n"
        f"  Input file:                {input_path.name} (encoding: {encoding_used})\n"
        f"  Output file:               {output_path}\n"
        f"  Original rows:             {metrics['original_rows']:,}\n"
        f"  Cleaned rows saved:        {metrics['cleaned_rows']:,}\n"
        f"  Duplicate rows removed:    {metrics['duplicates_removed']:,}\n"
        f"  Rows with spaces trimmed:  {metrics['rows_trimmed']:,}\n"
        f"  Date values standardized:  {metrics['date_values_standardized']:,}\n"
        f"  Missing values filled:     {metrics['missing_cells_filled']:,} cells "
        f"({metrics['rows_missing_filled']:,} rows)\n"
        f"  Total rows fixed:          {metrics['total_rows_fixed']:,}\n"
        f"  Numeric columns detected:  {len(metrics['numeric_cols'])} "
        f"({', '.join(metrics['numeric_cols']) or 'None'})\n"
        f"  Date columns detected:     {len(metrics['date_cols'])} "
        f"({', '.join(metrics['date_cols']) or 'None'})\n"
        f"  Text columns detected:     {len(metrics['text_cols'])} "
        f"({', '.join(metrics['text_cols']) or 'None'})"
    )
    print(summary_text)

    if show_popup:
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        try:
            messagebox.showinfo("Universal Cleaner - Done", summary_text)
        finally:
            root.destroy()

    return output_path


def main() -> None:
    if len(sys.argv) > 1:
        input_path = Path(sys.argv[1]).expanduser().resolve()
        if not input_path.exists():
            print(f"Error: File not found: {input_path}")
            sys.exit(1)
        run_cleaner(input_path, show_popup=False)
    else:
        input_path = pick_input_file()
        if input_path is None:
            print("No file selected. Exiting.")
            return
        run_cleaner(input_path, show_popup=True)


if __name__ == "__main__":
    main()
