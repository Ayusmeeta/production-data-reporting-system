# create_sample_data.py
#
# Run this ONCE to generate fake Excel files for testing.
# This lets you test main.py without needing real OneDrive files.
#
# Usage:  python create_sample_data.py


import pandas as pd
import numpy as np
import os
from datetime import datetime, timedelta

OUTPUT_FOLDER = "SampleProductionReports"
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

np.random.seed(42)

# We'll create 3 Excel files — one per month (like a real plant might have)
months = [
    ("March_2025",  datetime(2025, 3, 1),  31),
    ("April_2025",  datetime(2025, 4, 1),  30),
    ("May_2025",    datetime(2025, 5, 1),  15),   # partial month
]

for filename, start_date, days in months:
    dates = [start_date + timedelta(days=i) for i in range(days)]

    # 2 shifts per day → 2 rows per date
    rows = []
    for d in dates:
        for shift in ["Morning", "Evening"]:
            rows.append({
                "Date"                : d,
                "Shift"               : shift,
                "Kiln Temp"           : round(np.random.uniform(1380, 1460), 1),
                "Prod Qty"            : round(np.random.uniform(180, 260), 1),
                "Downtime (min)"      : int(np.random.choice([0, 0, 0, 15, 30, 45], p=[0.5, 0.15, 0.15, 0.1, 0.07, 0.03])),
            })

    df = pd.DataFrame(rows)
    path = os.path.join(OUTPUT_FOLDER, f"{filename}.xlsx")
    df.to_excel(path, index=False)
    print(f"Created: {path}  ({len(df)} rows)")

print(f"\nSample files are in the '{OUTPUT_FOLDER}' folder.")
print("Update ONEDRIVE_PATH in main.py to point to this folder for testing.")
