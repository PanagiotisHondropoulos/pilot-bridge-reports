"""Strain checker for Bridge Report."""
from __future__ import annotations
import os
from pathlib import Path
from dotenv import load_dotenv
import requests

# Load API key from secrets/.env
secrets_dir = Path(__file__).parent / "secrets"
load_dotenv(secrets_dir / ".env")
API_KEY = os.getenv("API_KEY")

RESENSYS_API_ROOT = "https://api.resensys.cloud/api/v3"


def _round_value(val, decimals=3):
    """Round a value to specified decimals if it's numeric, otherwise return as-is."""
    try:
        return f"{float(val):.{decimals}f}"
    except (ValueError, TypeError):
        return val


def check_strain(did: str) -> dict:
    """Check strain status for a device ID.
    
    Args:
        did: Device ID (sensor's device_id)
    
    Returns:
        Dict with keys: ok, raw, latest_time, explain, metrics
    """
    if not did:
        return {"ok": False, "error": "did required"}

    try:
        print(f"Checking strain for DID: {did}")
        r = requests.post(
            f"{RESENSYS_API_ROOT}/strain_status",
            headers={
                "X-API-Key": API_KEY,
                "Content-Type": "application/json"
            },
            json={"did": did}
        )
    except requests.RequestException as e:
        print(f"Error checking strain: {e}")
        return {"ok": False, "error": f"upstream error: {e}"}

    if r.status_code != 200:
        return {"ok": False, "status_code": r.status_code, "body": r.text}

    try:
        upstream = r.json()
    except ValueError:
        upstream = {}

    print(f"Strain backend response: {upstream}")
    print(f"  - status: {upstream.get('status')}")
    print(f"  - latest: {upstream.get('latest')}")
    print(f"  - info2: {upstream.get('info2')}")
    print(f"  - latest_time: {upstream.get('latest_time')}")

    # Extract values from upstream response
    status = upstream.get('status', '')
    latest = upstream.get('latest', '')
    info2 = upstream.get('info2', '')
    latest_time = upstream.get('latest_time', '')

    if status == "good" or status == "Καλή" or status == "Καλό":
        explain = f"Η ποιότητα των μετρήσεων του strain είναι ΚΑΛΗ με την τελευταία ακατέργαστη μέτρηση του strain να είναι {latest}."
    else:
        explain = f"Η ποιότητα των μετρήσεων του strain είναι ΑΔΥΝΑΜΗ, με την τελευταία ακατέργαστη μέτρηση του strain να είναι {latest}."

    # Determine if strain passed
    if isinstance(upstream.get("ok"), bool):
        passed = upstream["ok"]
    elif isinstance(status, str):
        s = status.lower()
        passed = ("ok" in s) or ("pass" in s) or ("good" in s) or ("within" in s) or ("καλή" in s) or ("καλό" in s)
    else:
        passed = False

    return {
        "ok": passed,
        "raw": upstream,
        "latest_time": latest_time,
        "explain": explain,
        "metrics": {"Strain": _round_value(latest), "Info2": _round_value(info2)}
    }
