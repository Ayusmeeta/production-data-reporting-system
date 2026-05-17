# main.py  —  OneDrive Excel Production Data Automation and
#             Reporting System
# Run this file every day:  python main.py

import os
import sqlite3
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from datetime import datetime


# STEP 0 ─ CONFIG  (only thing you ever change)

ONEDRIVE_PATH = r"C:\Users\Plant\OneDrive\ProductionReports"
# ONEDRIVE_PATH = "SampleProductionReports"   # for testing with generated sample data
DB_PATH       = "database.db"
REPORTS_DIR   = os.path.join(os.getcwd(), "reports")



COLUMN_MAP = {
    "date"                : "date",           # keep as-is
    "kiln temp"           : "kiln_temperature",
    "kiln temperature"    : "kiln_temperature",
    "prod qty"            : "production_quantity",
    "production quantity" : "production_quantity",
    "production_qty"      : "production_quantity",
    "shift"               : "shift",
    "downtime (min)"      : "downtime_minutes",
    "downtime_minutes"    : "downtime_minutes",
}

REQUIRED_COLUMNS = ["date", "kiln_temperature", "production_quantity"]


# STEP 1 ─ READ ALL EXCEL FILES FROM ONEDRIVE

def read_excel_files(folder_path: str) -> pd.DataFrame:
    """
    Walks through every .xlsx file in the OneDrive folder,
    reads each one, and stacks them all into a single DataFrame.
    """
    print(f"\n📂  Reading Excel files from: {folder_path}")

    if not os.path.exists(folder_path):
        raise FileNotFoundError(
            f"Folder not found: {folder_path}\n"
            "Make sure OneDrive is synced and the path is correct."
        )

    xlsx_files = [f for f in os.listdir(folder_path) if f.endswith(".xlsx")]

    if not xlsx_files:
        raise ValueError(f"No .xlsx files found in {folder_path}")

    frames = []
    for filename in xlsx_files:
        filepath = os.path.join(folder_path, filename)
        try:
            df = pd.read_excel(filepath)
            df["source_file"] = filename   # track which file each row came from
            frames.append(df)
            print(f"   ✅  {filename}  ({len(df)} rows)")
        except Exception as e:
            print(f"   ⚠️   Skipping {filename} — error: {e}")

    if not frames:
        raise ValueError("All Excel files failed to read.")

    combined = pd.concat(frames, ignore_index=True)
    print(f"\n   Total rows collected: {len(combined)}")
    return combined



# STEP 2 ─ CLEAN THE DATA

def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    1. Strips spaces from column names and lowercases them.
    2. Renames columns to standard names using COLUMN_MAP.
    3. Drops rows that are completely empty.
    4. Converts 'date' to proper datetime type.
    5. Removes duplicate rows.
    """
    print("\n🧹  Cleaning data …")

    # Normalize column names
    df.columns = df.columns.str.strip().str.lower()

    # Rename to standard names
    df = df.rename(columns=COLUMN_MAP)

    # Drop fully empty rows
    df = df.dropna(how="all")

    # Keep only rows that have ALL required columns filled
    existing_required = [c for c in REQUIRED_COLUMNS if c in df.columns]
    df = df.dropna(subset=existing_required)

    # Fix date column
    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"], errors="coerce")
        df = df.dropna(subset=["date"])          # remove unparseable dates
        df["date"] = df["date"].dt.normalize()   # strip time, keep date only

    # Remove exact duplicates
    before = len(df)
    df = df.drop_duplicates()
    removed = before - len(df)
    if removed:
        print(f"   Removed {removed} duplicate rows")

    print(f"   Clean rows ready: {len(df)}")
    return df



# STEP 3 ─ SAVE TO SQLITE DATABASE

def save_to_database(df: pd.DataFrame, db_path: str) -> None:
    """
    Writes the cleaned DataFrame into the SQLite database.
    'if_exists=replace' means the table is refreshed every run.
    Switch to 'append' if you want to keep old data.
    """
    print(f"\n💾  Saving to database: {db_path}")

    conn = sqlite3.connect(db_path)
    df.to_sql("production", conn, if_exists="replace", index=False)
    conn.close()

    print(f"   {len(df)} rows saved to table 'production'")



# STEP 4 ─ GENERATE DAILY REPORT (Excel)

def generate_report(df: pd.DataFrame, output_dir: str) -> str:
    """
    Groups data by date and computes daily totals / averages.
    Writes a formatted Excel report.
    Returns the path to the saved report.
    """
    print(f"\n📊  Generating daily report …")
    os.makedirs(output_dir, exist_ok=True)

    # Build summary table 
    agg_dict = {}
    if "production_quantity" in df.columns:
        agg_dict["production_quantity"] = "sum"
    if "kiln_temperature" in df.columns:
        agg_dict["kiln_temperature"] = "mean"
    if "downtime_minutes" in df.columns:
        agg_dict["downtime_minutes"] = "sum"

    if not agg_dict or "date" not in df.columns:
        print("   ⚠️  Not enough columns to build a summary. Skipping report.")
        return ""

    summary = df.groupby("date").agg(agg_dict).round(2).reset_index()
    summary.rename(columns={
        "date"                : "Date",
        "production_quantity" : "Total Production (tonnes)",
        "kiln_temperature"    : "Avg Kiln Temp (°C)",
        "downtime_minutes"    : "Total Downtime (min)",
    }, inplace=True)
    summary.sort_values("Date", inplace=True)

    # ── Write to Excel with basic formatting ─
    today_str   = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    report_path = os.path.join(output_dir, f"daily_report_{today_str}.xlsx")

    with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Daily Summary", index=False)

        # Auto-size columns for readability
        ws = writer.sheets["Daily Summary"]
        for col in ws.columns:
            max_len = max(len(str(cell.value)) for cell in col if cell.value)
            ws.column_dimensions[col[0].column_letter].width = max_len + 4

    print(f"   Report saved: {report_path}")
    return report_path



# STEP 5 ─ GENERATE CHARTS (PNG image)

def generate_charts(df: pd.DataFrame, output_dir: str) -> None:
    """
    Creates two charts:
      • Production quantity over time (bar chart)
      • Kiln temperature over time  (line chart)
    Saves both as a single PNG file.
    """
    print(f"\n📈  Generating charts …")

    if "date" not in df.columns:
        print("   ⚠️  No date column found. Skipping charts.")
        return

    # Daily summary for charting
    agg_dict = {}
    if "production_quantity" in df.columns:
        agg_dict["production_quantity"] = "sum"
    if "kiln_temperature" in df.columns:
        agg_dict["kiln_temperature"] = "mean"

    if not agg_dict:
        print("   ⚠️  Nothing to chart.")
        return

    summary = df.groupby("date").agg(agg_dict).reset_index()
    summary.sort_values("date", inplace=True)

    n_charts = len(agg_dict)
    fig, axes = plt.subplots(n_charts, 1, figsize=(12, 5 * n_charts))
    if n_charts == 1:
        axes = [axes]

    fig.suptitle("Production Dashboard", fontsize=15, fontweight="bold")

    idx = 0
    if "production_quantity" in summary.columns:
        ax = axes[idx]
        ax.bar(summary["date"], summary["production_quantity"], color="steelblue", width=0.6)
        ax.set_title("Daily Production Quantity")
        ax.set_ylabel("Tonnes")
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%d-%b"))
        ax.xaxis.set_major_locator(mdates.AutoDateLocator())
        plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha="right")
        ax.grid(axis="y", linestyle="--", alpha=0.5)
        idx += 1

    if "kiln_temperature" in summary.columns:
        ax = axes[idx]
        ax.plot(summary["date"], summary["kiln_temperature"],
                color="tomato", marker="o", linewidth=2, markersize=5)
        ax.set_title("Average Daily Kiln Temperature")
        ax.set_ylabel("Temperature (°C)")
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%d-%b"))
        ax.xaxis.set_major_locator(mdates.AutoDateLocator())
        plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha="right")
        ax.grid(linestyle="--", alpha=0.5)

    plt.tight_layout()
    today_str  = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    chart_path = os.path.join(output_dir, f"chart_{today_str}.png")
    plt.savefig(chart_path, dpi=150, bbox_inches="tight")
    plt.close()
    print(f"   Chart saved: {chart_path}")



# MAIN — runs all steps in order

def main():
    print("=" * 55)
    print("  OneDrive Excel Production Data Automation System")
    print(f"  Run time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 55)

    try:
        raw_data    = read_excel_files(ONEDRIVE_PATH)   # Step 1
        clean       = clean_data(raw_data)              # Step 2
        save_to_database(clean, DB_PATH)                # Step 3
        generate_report(clean, REPORTS_DIR)             # Step 4
        generate_charts(clean, REPORTS_DIR)             # Step 5

        print("\n✅  All done! Check the 'reports/' folder.\n")

    except FileNotFoundError as e:
        print(f"\n❌  Folder error: {e}\n")
    except ValueError as e:
        print(f"\n❌  Data error: {e}\n")
    except Exception as e:
        print(f"\n❌  Unexpected error: {e}\n")
        raise


if __name__ == "__main__":
    main()

print(f"\nReports saved in: {os.path.abspath(REPORTS_DIR)}")
input("Press Enter to exit…")