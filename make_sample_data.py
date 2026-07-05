"""
Generates a deliberately messy sample input file (duplicates, blank
fields, inconsistent casing) so the pipeline has something realistic
to clean. Run once: python make_sample_data.py
"""
import pandas as pd
import os

OUT_PATH = os.path.join(os.path.dirname(__file__), "sample_data", "raw_site_reports.xlsx")
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)

rows = [
    {"site_id": "S001", "site_name": "Aveiro Bridge", "date": "2026-05-01", "hours_worked": 40, "status": "Completed"},
    {"site_id": "S001", "site_name": "aveiro bridge", "date": "2026-05-01", "hours_worked": 40, "status": "completed"},  # duplicate, inconsistent casing
    {"site_id": "S002", "site_name": "Porto Warehouse", "date": "2026-05-02", "hours_worked": None, "status": "In Progress"},  # missing hours
    {"site_id": "S003", "site_name": "Lisboa Office Park", "date": "2026-05-03", "hours_worked": 32, "status": "Delayed"},
    {"site_id": "S004", "site_name": "", "date": "2026-05-04", "hours_worked": 28, "status": "Completed"},  # missing name
    {"site_id": "S005", "site_name": "Coimbra Tunnel", "date": "2026-05-05", "hours_worked": 55, "status": "completed"},
    {"site_id": "S005", "site_name": "Coimbra Tunnel", "date": "2026-05-05", "hours_worked": 55, "status": "Completed"},  # exact duplicate
]

df = pd.DataFrame(rows)
df.to_excel(OUT_PATH, index=False)
print(f"Created {OUT_PATH}")
