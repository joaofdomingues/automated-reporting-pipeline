# Automated Reporting & Data Pipeline

Cleans messy site-report Excel data (duplicates, inconsistent casing,
missing values) and produces a formatted Excel report with a cleaned
data sheet and a summary sheet.

## Setup
```bash
pip install -r requirements.txt
python make_sample_data.py    # generates a deliberately messy sample file
```

## Run
```bash
python pipeline.py
```

Output: `site_report_clean.xlsx` with two sheets — "Cleaned Data" and
"Summary" (total hours per status), with formatted headers.

## What this demonstrates
- pandas data cleaning: deduplication, normalization, missing-value handling
- Business-rule logic (drop invalid rows, flag missing data)
- openpyxl for formatted Excel report generation
- Clear logging of what the pipeline changed
