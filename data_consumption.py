"""
Data consumption calculator for BridgeReport.

Fetches total data consumption from MySQL database for sensor IDs
during a specified time period.
"""

from __future__ import annotations

import os
from pathlib import Path
from dotenv import load_dotenv
import mysql.connector

# Load credentials from secrets/.env
secrets_dir = Path(__file__).parent / "secrets"
load_dotenv(secrets_dir / ".env")

MYSQL_USER = os.getenv("SQL_USERNAME")
MYSQL_PASSWORD = os.getenv("SQL_PASSWORD")
MYSQL_HOST = "resensys.net"
MYSQL_PORT = 3306


def get_site_data_consumption(start_utc: str, end_utc: str, site_ids: list[str]) -> float:
    """
    Returns total data consumption in MB from gateways in specified time period.

    Args:
        start_utc: Start time in UTC format (e.g., "2025-06-06")
        end_utc: End time in UTC format (e.g., "2025-08-06")
        site_ids: List of site/sensor IDs to query

    Returns:
        Total data consumption in MB as float
    """
    if not MYSQL_USER or not MYSQL_PASSWORD:
        print("     ! MySQL credentials not found in secrets/.env")
        return 0.0

    total = 0.0
    for sid in site_ids:
        sql = f"""
        SELECT SUM(Optional)/1000000 AS Data_Consumption_Total_MB 
        FROM `Data_{sid.replace("-","")}`.`Data.0000{sid.replace("-","")}.{sid.replace("-","")}.3003` 
        WHERE Time BETWEEN "{start_utc}" AND "{end_utc}";
        """

        conn = mysql.connector.connect(
            host=MYSQL_HOST,
            port=MYSQL_PORT,
            user=MYSQL_USER,
            password=MYSQL_PASSWORD,
            database='sensors',
            use_pure=True
        )
        try:
            cur = conn.cursor()
            cur.execute(sql)
            result = cur.fetchall()
            subtotal = result[0][0] if result else None
            if subtotal is not None:
                total += float(subtotal)
        except Exception as e:
            print(f"     ! Data consumption query failed for {sid}: {e}")
        finally:
            try:
                cur.close()
            except Exception:
                pass
            conn.close()

    return total
