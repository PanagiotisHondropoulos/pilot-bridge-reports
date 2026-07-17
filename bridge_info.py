"""
Bridge info fetching and tag-map building.

Encapsulates all API calls (bridge API + Resensys) and the logic
that flattens an API response into a {TAG: value} dictionary for
docx placeholder replacement.
"""

from __future__ import annotations

import json
import re
from typing import Any, Dict

import requests

try:
    from pyproj import Transformer as _ProjTransformer
except ImportError:
    _ProjTransformer = None

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
API_URL = "https://lms4.globiled.com/Bridges_api/bridges_api_new.php"

RESENSYS_LOGIN_URL = "https://resensys.net:8443/login"
RESENSYS_REGISTRATION_URL = "https://resensys.net:8443/api/v2/registration2"
RESENSYS_USERNAME = "Vassilis"
RESENSYS_PASSWORD = "eFPcZ9F32c3K"


# ---------------------------------------------------------------------------
# Data fetching
# ---------------------------------------------------------------------------
def fetch_bridge(code_name: str, timeout: int = 30) -> Dict[str, Any]:
    """Call the bridge API and return parsed JSON."""
    resp = requests.get(API_URL, params={"code_name": code_name}, timeout=timeout)
    resp.raise_for_status()
    return resp.json()


def fetch_site_ids(code_name: str, timeout: int = 30) -> list[str]:
    """Call the bridge API and extract all site_id values from the 'sites' array."""
    data = fetch_bridge(code_name, timeout=timeout)
    sites = data.get("sites", [])
    return [s["site_id"] for s in sites if "site_id" in s]


def resensys_login(
    username: str = RESENSYS_USERNAME,
    password: str = RESENSYS_PASSWORD,
    timeout: int = 30,
    max_attempts: int = 3,
) -> tuple[requests.Session, str]:
    """Full login to Resensys: GET login page for CSRF, POST credentials, return (session, csrftoken)."""
    import time
    import random
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    
    last_exc: Exception | None = None
    
    for attempt in range(max_attempts):
        try:
            session = requests.Session()
            session.headers.update({
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36"
            })
            # Step 1: follow the 301 redirect to get csrftoken cookie
            r0 = session.get(RESENSYS_LOGIN_URL, timeout=timeout, verify=False, allow_redirects=True)
            csrftoken_cookie = session.cookies.get("csrftoken", "")
            # Extract csrfmiddlewaretoken from form HTML (different from cookie value)
            import re as _re
            m = _re.search(r'name="csrfmiddlewaretoken"\s+value="([^"]+)"', r0.text)
            csrf_form_token = m.group(1) if m else csrftoken_cookie
            # Step 2: POST to /login/ using form token
            login_post_url = "https://resensys.net:8443/login/"
            r1 = session.post(
                login_post_url,
                data={"username": username, "password": password, "csrfmiddlewaretoken": csrf_form_token, "next": "/"},
                headers={"X-CSRFToken": csrf_form_token, "Referer": RESENSYS_LOGIN_URL},
                timeout=timeout,
                verify=False,
                allow_redirects=True,
            )
            r1.raise_for_status()
            print(f"     [debug] login response status: {r1.status_code}")
            print(f"     [debug] login cookies: {dict(session.cookies)}")
            csrftoken = session.cookies.get("csrftoken", csrf_form_token)
            return session, csrftoken
        except Exception as e:
            last_exc = e
            if attempt < max_attempts - 1:
                sleep_time = 2 ** attempt
                jitter = random.uniform(0.5, 1.5)
                actual_sleep = sleep_time * jitter
                print(f"     [debug] login attempt {attempt + 1}/{max_attempts} failed: {e}, retrying in {actual_sleep:.1f}s...")
                time.sleep(actual_sleep)
            else:
                print(f"     [debug] login POST exception: {e}")
                raise


def get_site_name(
    session: requests.Session,
    csrftoken: str,
    site_id: str,
    username: str = RESENSYS_USERNAME,
    timeout: int = 30,
) -> Dict[str, Any]:
    """POST to Resensys ajax/getSiteName/ and return parsed JSON."""
    url = "https://resensys.net:8443/ajax/getSiteName/"
    r = session.post(
        url,
        data={"username": username, "SID": site_id},
        headers={
            "X-CSRFToken": csrftoken,
            "X-Requested-With": "XMLHttpRequest",
            "Referer": f"https://resensys.net:8443/graph/{site_id}/",
        },
        timeout=timeout,
        verify=False,
    )
    r.raise_for_status()
    if not r.text:
        return {}
    return r.json()


# ---------------------------------------------------------------------------
# Flatten JSON -> {TAG: value} map
# ---------------------------------------------------------------------------
def _stringify(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def _clean_description(text: str) -> str:
    """Clean up description text: remove extra newlines, normalize whitespace."""
    if not text:
        return ""
    # Replace \r\n and \n with space
    text = text.replace("\r\n", " ").replace("\n", " ")
    # Replace multiple spaces with single space
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def build_tag_map(data: Dict[str, Any]) -> Dict[str, str]:
    """Flatten the API response into a flat {UPPERCASE_TAG: str} mapping.

    Rules:
      - Top-level scalar keys -> {KEY}
      - `bridge_info` keys exposed both as {KEY} and {BRIDGE_INFO_KEY}
      - Nested dicts flattened with `_` separator
      - Lists stored as JSON under their key (available for custom use)
    """
    tags: Dict[str, str] = {}

    # Handle new API structure: regions->bridges->bridge_info
    # Extract bridge_info from nested structure if present
    if "regions" in data and not "bridge_info" in data:
        for region in data.get("regions", []):
            for bridge in region.get("bridges", []):
                if "bridge_info" in bridge and bridge["bridge_info"] is not None:
                    # Flatten bridge_info into data for processing
                    data = {**data, **bridge}
                    break
                else:
                    # If bridge_info is null, use bridge-level fields
                    data = {**data, **bridge}
                    # Map location to BRIDGE_INFO_NAME for compatibility
                    if "location" in bridge:
                        data["BRIDGE_INFO_NAME"] = bridge["location"]
                break
            break  # Only process first bridge

    def add(key: str, value: Any) -> None:
        val = _stringify(value)
        # Clean up description fields
        if "DESCRIPTION" in key.upper():
            val = _clean_description(val)
        tags[key.upper()] = val

    for k, v in data.items():
        if isinstance(v, dict):
            for sub_k, sub_v in v.items():
                add(f"{k}_{sub_k}", sub_v)
            if k == "bridge_info":
                for sub_k, sub_v in v.items():
                    add(sub_k, sub_v)  # also as top-level shortcut
        else:
            add(k, v)

    # WGS84 -> EGSA87 conversion
    egsa_x, egsa_y = None, None
    try:
        lat = float(tags.get("BRIDGE_INFO_LAT") or tags.get("LAT", ""))
        lng = float(tags.get("BRIDGE_INFO_LNG") or tags.get("LNG", ""))
        if _ProjTransformer is None:
            raise ImportError("pyproj not installed")
        transformer = _ProjTransformer.from_crs("EPSG:4326", "EPSG:2100", always_xy=True)
        egsa_x, egsa_y = transformer.transform(lng, lat)
    except Exception:
        pass
    # Fallback: parse EGSA coords from description "(X, Y)" pattern
    if egsa_x is None:
        desc = tags.get("BRIDGE_INFO_DESCRIPTION", "") or tags.get("DESCRIPTION", "")
        m = re.search(r'\((\d+[\d.,]+)\s*,\s*(\d+[\d.,]+)\)', desc)
        if m:
            try:
                egsa_x = float(m.group(1).replace(",", "."))
                egsa_y = float(m.group(2).replace(",", "."))
            except ValueError:
                pass
    if egsa_x is not None:
        tags["EGSA_X"] = f"{egsa_x:.2f}"
        tags["EGSA_Y"] = f"{egsa_y:.2f}"
        tags["BRIDGE_INFO_EGSA_X"] = tags["EGSA_X"]
        tags["BRIDGE_INFO_EGSA_Y"] = tags["EGSA_Y"]

    # Derived split tags
    for base in ("BRIDGE_INFO_XWROTHETHSH", "XWROTHETHSH"):
        if base in tags:
            tags[f"{base}_0"] = tags[base].split("/")[0].strip()
    for base in ("BRIDGE_INFO_DIASTASEIS_ODOSTRWMATOS", "DIASTASEIS_ODOSTRWMATOS"):
        if base in tags:
            tags[f"{base}_0"] = tags[base].split("/")[0].strip()

    # Image URL - use image_urls from new API (first URL only)
    image_urls_raw = tags.get("BRIDGE_INFO_IMAGE_URLS") or tags.get("IMAGE_URLS", "")
    if image_urls_raw:
        try:
            urls = json.loads(image_urls_raw)
            if isinstance(urls, list) and urls:
                image_url = urls[0]
                tags["BRIDGE_INFO_IMAGE"] = image_url
                tags["IMAGE"] = image_url
        except json.JSONDecodeError:
            pass

    # Google Maps link from lat/lng
    lat = tags.get("BRIDGE_INFO_LAT") or tags.get("LAT")
    lng = tags.get("BRIDGE_INFO_LNG") or tags.get("LNG")
    if lat and lng:
        tags["GOOGLE_MAPS_LINK"] = f"https://www.google.com/maps?q={lat},{lng}"

    return tags
