# query_db.py  —  Run quick queries on the database
#
# Usage examples:
#   python query_db.py → show last 10 rows
#   python query_db.py "SELECT date, SUM(production_quantity) FROM production GROUP BY date"

import sqlite3
import pandas as pd
import sys

DB_PATH = "database.db"

def run_query(sql: str) -> pd.DataFrame:
    conn = sqlite3.connect(DB_PATH)
    df   = pd.read_sql_query(sql, conn)
    conn.close()
    return df

if __name__ == "__main__":
    if len(sys.argv) > 1:
        sql = sys.argv[1]
    else:
        # Default: show summary
        sql = """
            SELECT
                date,
                ROUND(SUM(production_quantity), 1)  AS total_production,
                ROUND(AVG(kiln_temperature), 1)     AS avg_kiln_temp
            FROM production
            GROUP BY date
            ORDER BY date DESC
            LIMIT 10
        """

    try:
        result = run_query(sql)
        print(result.to_string(index=False))
    except Exception as e:
        print(f"Error: {e}")
        print("Have you run main.py at least once to create the database?")