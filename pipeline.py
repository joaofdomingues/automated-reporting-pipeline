"""
Automated Reporting & Data Pipeline
-------------------------------------
Reads a raw site-report Excel file, applies cleaning/business rules
(deduplication, normalization, missing-value handling), and writes a
formatted Excel report with a summary sheet.

Usage:
    python pipeline.py
    python pipeline.py --input path/to/raw.xlsx --output path/to/report.xlsx
"""
import argparse
import os
import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    # Normalize text fields: strip whitespace, consistent casing for comparison
    df["site_name"] = df["site_name"].astype(str).str.strip()
    df["status"] = df["status"].astype(str).str.strip().str.title()

    # Drop rows with missing site_name (can't report on unnamed sites)
    before = len(df)
    df = df[df["site_name"].str.len() > 0]
    dropped_missing_name = before - len(df)

    # Deduplicate on (site_id, date), case-insensitive on site_name,
    # keeping the first occurrence
    df["_dedup_key"] = df["site_id"].astype(str) + "|" + df["date"].astype(str) + "|" + df["site_name"].str.lower()
    before = len(df)
    df = df.drop_duplicates(subset="_dedup_key", keep="first").drop(columns="_dedup_key")
    dropped_duplicates = before - len(df)

    # Fill missing hours_worked with 0 and flag it
    df["hours_missing"] = df["hours_worked"].isna()
    df["hours_worked"] = df["hours_worked"].fillna(0)

    print(f"Cleaning summary: dropped {dropped_missing_name} rows with missing site name, "
          f"removed {dropped_duplicates} duplicate rows, "
          f"flagged {int(df['hours_missing'].sum())} rows with missing hours.")

    return df.reset_index(drop=True)


def build_summary(df: pd.DataFrame) -> pd.DataFrame:
    summary = df.groupby("status", as_index=False)["hours_worked"].sum()
    summary = summary.rename(columns={"hours_worked": "total_hours"})
    return summary


def write_report(df: pd.DataFrame, summary: pd.DataFrame, output_path: str):
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Cleaned Data", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)

    # Light formatting pass: bold headers, autosize columns
    from openpyxl import load_workbook
    wb = load_workbook(output_path)
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill
        for col_cells in ws.columns:
            length = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
            ws.column_dimensions[get_column_letter(col_cells[0].column)].width = length + 4
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description="Automated Reporting & Data Pipeline")
    parser.add_argument("--input", default=os.path.join(os.path.dirname(__file__), "sample_data", "raw_site_reports.xlsx"))
    parser.add_argument("--output", default=os.path.join(os.path.dirname(__file__), "site_report_clean.xlsx"))
    args = parser.parse_args()

    df = pd.read_excel(args.input)
    print(f"Loaded {len(df)} raw rows from {args.input}")

    cleaned = clean_data(df)
    summary = build_summary(cleaned)
    write_report(cleaned, summary, args.output)

    print(f"Saved cleaned report with {len(cleaned)} rows to {args.output}")


if __name__ == "__main__":
    main()
