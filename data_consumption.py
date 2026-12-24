"""
Data consumption calculator for BridgeReport.

Fetches total data consumption from MySQL database for site IDs
during a specified time period.
"""

from __future__ import annotations

import os
import re
from datetime import datetime, timedelta
from pathlib import Path
from dotenv import load_dotenv
import mysql.connector

# Load credentials from secrets/.env
secrets_dir = Path(__file__).parent / "secrets"
load_dotenv(secrets_dir / ".env")

MYSQL_USER = os.getenv("SQL_USERNAME")
MYSQL_PASSWORD = os.getenv("SQL_PASSWORD")
# 20.123.85.147 since 24/12/2026 (resensys.net:3306 is not reachable); a
# "resensys.net" still stored in a credentials.json means that same server.
MYSQL_HOST = os.getenv("SQL_HOST") or "20.123.85.147"
if MYSQL_HOST.strip().lower() == "resensys.net":
    MYSQL_HOST = "20.123.85.147"
MYSQL_PORT = int(os.getenv("SQL_PORT", "3306"))

_MYSQL_FALLBACK_HOSTS: list[str] = []


def _sum_gateway_usage(start_utc, end_utc, site_ids, select):
    start = datetime.fromisoformat(start_utc)
    end = datetime.fromisoformat(end_utc)
    finish_operator = "<="
    if len(end_utc) == 10:
        end += timedelta(days=1)
        finish_operator = "<"

    sites = list(dict.fromkeys(site_ids))
    if not sites or any(not re.fullmatch(r"[0-9A-Fa-f]{2}-[0-9A-Fa-f]{2}", sid) for sid in sites):
        print("     ! Missing or invalid gateway site ID")
        return None

    total_bytes = 0
    complete = True
    for sid in sites:
        key = sid.replace("-", "")
        sql = (
            f"SELECT SUM(Optional) FROM `Data_{key}`.`Data.0000{key}.{key}.3003` "
            f"WHERE Time >= %s AND Time {finish_operator} %s"
        )
        try:
            rows = select(sql, (start, end))
        except Exception as exc:
            print(f"     ! MySQL consumption query failed for {sid} ({type(exc).__name__})")
            complete = False
            continue
        subtotal = rows[0][0] if rows else None
        if subtotal is None:
            print(f"     ! MySQL {sid}: no recorded consumption")
            complete = False
        else:
            site_bytes = int(subtotal)
            total_bytes += site_bytes
            print(f"     MySQL {sid}: {site_bytes / 1_000_000:.4f} MB")
    return total_bytes / 1_000_000 if complete else None


def get_site_data_consumption(start_utc: str, end_utc: str, site_ids: list[str], *, select=None) -> float | None:
    """Get measured cellular MB for all sites, including the final calendar day.

    DB reports pass the active read-only SELECT method. API reports use the
    separately configured MySQL connection. An incomplete total is unavailable.
    """
    if select is not None:
        return _sum_gateway_usage(start_utc, end_utc, site_ids, select)

    if not MYSQL_USER or not MYSQL_PASSWORD:
        print("     ! MySQL credentials not found in secrets/.env")
        return None

    hosts_to_try = [MYSQL_HOST] + [h for h in _MYSQL_FALLBACK_HOSTS if h != MYSQL_HOST]
    for host in hosts_to_try:
        try:
            conn = mysql.connector.connect(
                host=host,
                port=MYSQL_PORT,
                user=MYSQL_USER,
                password=MYSQL_PASSWORD,
                use_pure=True,
                connect_timeout=15,
            )
        except Exception as exc:
            print(f"     ! MySQL consumption connection failed ({type(exc).__name__})")
            continue

        try:
            cur = conn.cursor()
            try:
                def query(sql, params):
                    cur.execute(sql, params)
                    return cur.fetchall()

                return _sum_gateway_usage(start_utc, end_utc, site_ids, query)
            finally:
                cur.close()
        finally:
            conn.close()

    print("     ! Could not connect to MySQL on any host")
    return None
