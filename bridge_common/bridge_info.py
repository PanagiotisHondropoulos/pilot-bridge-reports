"""
Bridge info fetching and tag-map building.

SHARED: edited in 75 Software/bridge_common and copied into Pilot and TER/from_BridgeReport_Codebase by bridge_common/sync_common.py. Do not edit a project copy.

Encapsulates all API calls (bridge API + Resensys portal) and the logic
that flattens an API response into a {TAG: value} dictionary for
docx placeholder replacement.

Credentials
    The Resensys portal login is read from the environment variables
    RESENSYS_USERNAME and RESENSYS_PASSWORD. A `secrets/.env` file beside
    this module is loaded first (python-dotenv when installed, else a
    minimal KEY=VALUE reader); a variable already set in the environment
    (e.g. by the GUI) wins over the file. No credential lives in this source.

Hosts
    Only the Greek Resensys deployment, via resensys_hosts. There is no
    fallback to any other host: when the Greek portal fails, login fails.

Pacing
    Every request to the Resensys portal (login page, login POST,
    getSiteName) goes through the shared api_rate_limiter: a concurrency
    slot, the aggregate request gap and the circuit breaker. A login costs
    two paced requests. The bridges API (not a Resensys host) is not paced.
"""

from __future__ import annotations

import json
import os
import random
import re
import time
from pathlib import Path
from typing import Any, Dict

import requests

from resensys_hosts import (API_ROOT, BRIDGES_API_URL, PORTAL_LOGIN_URL,  # noqa: F401 (API_ROOT re-exported)
                            PORTAL_REGISTRATION_URL, PORTAL_SITENAME_URL,
                            portal_graph_referer)
import api_rate_limiter as _rate

try:  # the shared batch module (report_batch.py); optional so this file runs on its own
    from report_batch import note_gave_up
except ImportError:  # pragma: no cover
    def note_gave_up() -> None:
        pass

try:
    from pyproj import Transformer as _ProjTransformer
except ImportError:
    _ProjTransformer = None

# ---------------------------------------------------------------------------
# Manual Pilot_Date_Start / Pilot_Date_Finish overrides
# (DB stores day/month swapped for these bridges; correct values here)
# ---------------------------------------------------------------------------
_MANUAL_PILOT_DATE_OVERRIDES: dict[str, tuple[str, str]] = {
    "ΒΟΑ_001_ΦΟΝ": ("2026-04-03", "2026-06-03"),
}


# ---------------------------------------------------------------------------
# Manual Monthly_1_Date_Start overrides (from Monthly Reports-progress.xlsx Col F)
# ---------------------------------------------------------------------------
_MANUAL_MONTHLY_DATE_OVERRIDES: dict[str, str] = {
    "ΗΠΕ_004_ΚΟΝ": "2026-03-08",
    "ΗΠΕ_005_ΣΠΗ": "2026-03-06",
    "ΗΠΕ_006_ΑΓΙ": "2026-03-10",
    "ΗΠΕ_011_ΚΟΡ": "2026-04-04",
    "ΗΠΕ_013_ΠΑΛ": "2026-04-07",
    "ΗΠΕ_014_ΠΕΡ": "2026-04-06",
    "ΗΠΕ_015_ΤΖΑ": "2026-04-02",
    "ΚΡ_005_ΔΕΜ": "2025-09-30",
    "ΚΡ_006_ΠΟΜ": "2025-09-29",
    "ΚΡ_010_ΤΑΥ": "2025-11-03",
    "ΚΡ_011_ΚΑΡ": "2025-10-12",
    "ΔΕ_008_ΣΠΟ": "2025-01-11",
    "ΔΕ_013_ΠΕΙ": "2025-11-08",
    "ΔΕ_014_ΚΑΒ": "2025-08-10",
    "ΝΟΑ_001_ΓΑΙ": "2026-04-02",
    "ΝΟΑ_002_ΦΟΝ": "2026-04-03",
    "ΝΟΑ_003_ΑΣΚ": "2026-04-05",
    "ΝΟΑ_004_ΚΗΠ": "2026-04-07",
    "ΝΟΑ_005_ΤΡΑ": "2026-03-24",
    "ΝΟΑ_006_ΑΦΑ": "2026-03-27",
    "ΝΟΑ_007_ΛΟΥ": "2026-03-30",
    "ΝΟΑ_008_ΚΟΛ": "2026-03-22",
    "ΝΟΑ_009_ΣΚΟ": "2026-04-09",
    "ΝΟΑ_010_ΛΑΧ": "2026-04-11",
    "ΝΟΑ_011_ΓΕΝ": "2026-04-12",
    "ΝΟΑ_012_ΦΙΛ": "2026-04-25",
    "ΝΟΑ_013_ΧΑΛ": "2026-04-21",
    "ΝΟΑ_014_ΜΕΣ": "2026-04-19",
    "ΝΟΑ_015_ΤΙΓ": "2026-04-23",
    "ΒΟΑ_001_ΦΟΝ": "2026-04-06",
    "ΒΟΑ_002_ΣΤΑ": "2026-04-29",
    "ΒΟΑ_003_ΑΓΕ": "2026-03-25",
    "ΒΟΑ_004_ΕΥ1": "2026-03-27",
    "ΒΟΑ_005_ΕΥ2": "2026-03-30",
    "ΒΟΑ_006_ΣΕΔ": "2026-04-02",
    "ΒΟΑ_007_ΠΕΤ": "2026-05-03",
    "ΒΟΑ_008_ΗΡΑ": "2026-04-16",
    "ΒΟΑ_009_ΣΙΔ": "2026-05-03",
    "ΒΟΑ_010_ΣΤΕ": "2026-05-03",
    "ΒΟΑ_013_ΒΑΡ": "2026-05-03",
    "ΒΟΑ_011_ΔΕΗ": "2026-04-09",
    "ΒΟΑ_012_ΚΟΚ": "2026-04-11",
    "ΑΜΘ_008_ΤΡΕ": "2026-04-17",
    "ΑΜΘ_009_ΜΑΚ": "2026-04-18",
    "ΑΜΘ_010_ΑΡΔ": "2026-04-19",
    "ΑΜΘ_011_ΔΙΔ": "2026-04-20",
    "ΑΜΘ_012_ΕΡΥ": "2026-04-21",
    "ΑΜΘ_013_ΚΥΠ": "2026-04-24",
    "ΑΜΘ_014_ΝΕΣ": "2026-04-04",
    "ΑΜΘ_015_ΕΙΣ": "2026-04-05",
    "ΑΜΘ_016_ΛΙΜ": "2026-04-06",
    "ΑΜΘ_017_ΕΞΟ": "2026-04-07",
    "ΑΜΘ_018_ΔΟΞ": "2026-04-10",
    "ΑΜΘ_019_ΚΑΛ": "2026-04-11",
    "ΑΜΘ_020_ΝΕΥ": "2026-04-12",
    "ΚΜΑ_001_Β01": "2026-05-02",
    "ΚΜΑ_002_Β07": "2026-05-03",
    "ΚΜΑ_003_Β08": "2026-05-01",
    "ΙΟΝ_007_ΑΓΟ": "2026-04-28",
    "ΙΟΝ_008_ΚΕΦ": "2026-04-25",
    "ΙΟΝ_009_ΞΙΦ": "2026-04-27",
    "ΙΟΝ_010_ΜΚΑ": "2026-04-28",
    "ΙΟΝ_011_ΧΕΙ": "2026-05-01",
    "ΙΟΝ_012_ΠΟΡ": "2026-05-03",
    "ΑΤΤ_036_ΚΟΣ": "2025-07-09",
    "ΠΕΛ_010_ΜΑΓ": "2026-02-21",
    "ΠΕΛ_015_ΥΦΙ": "2026-03-05",
    "ΠΕΛ_016_ΠΟΡ": "2026-03-04",
    "ΠΕΛ_017_ΚΑΣ": "2026-03-14",
    "ΠΕΛ_018_ΧΚΜ": "2026-04-28",
}


def _apply_monthly_date_overrides(data: Dict[str, Any], code_name: str) -> None:
    if code_name not in _MANUAL_MONTHLY_DATE_OVERRIDES:
        return
    new_date = _MANUAL_MONTHLY_DATE_OVERRIDES[code_name]
    for region in data.get("regions", []):
        for bridge in region.get("bridges", []):
            for site in bridge.get("sites", []):
                for sensor in site.get("sensors", []):
                    sensor["Monthly_1_Date_Start"] = new_date


def _apply_pilot_date_overrides(data: Dict[str, Any], code_name: str) -> None:
    if code_name not in _MANUAL_PILOT_DATE_OVERRIDES:
        return
    new_start, new_finish = _MANUAL_PILOT_DATE_OVERRIDES[code_name]
    for region in data.get("regions", []):
        for bridge in region.get("bridges", []):
            for site in bridge.get("sites", []):
                for sensor in site.get("sensors", []):
                    sensor["Pilot_Date_Start"] = new_start
                    sensor["Pilot_Date_Finish"] = new_finish


# ---------------------------------------------------------------------------
# Installation date
# ---------------------------------------------------------------------------
#: A bridge's sensors were installed on the first day of its pilot report
#: period -- Pilot_Date_Start, after the manual overrides above. There are
#: no measurements before that day, so no report window may begin earlier:
#: clamp_window() truncates a start date that does, and warns. The same
#: rule, under the same names, lives in the Bimonthly (report_dates.py),
#: TER (ter_report.py) and Monthly (pull_bridge_info.py) projects.
INSTALLATION_DATE_FIELD = "Pilot_Date_Start"


def installation_date(sensors: list[dict], code_name: str | None = None) -> str:
    """'YYYY-MM-DD' of the first non-empty Pilot_Date_Start across
    `sensors`, or '' when none states one.

    With `code_name` (TER's call form), a manual pilot-date override for
    that bridge wins, so sensors that did not pass through fetch_bridge()
    still get the corrected date."""
    if code_name and code_name in _MANUAL_PILOT_DATE_OVERRIDES:
        return _MANUAL_PILOT_DATE_OVERRIDES[code_name][0]
    for sensor in sensors:
        value = str(sensor.get(INSTALLATION_DATE_FIELD) or "")[:10]
        if value:
            return value
    return ""


def clamp_window(start: str, end: str, installed: str, label: str = "",
                 warn=print) -> tuple[str, str]:
    """Truncate a 'YYYY-MM-DD' window so it begins no earlier than
    `installed`, warning (through `warn`) when it did. Also warns when the
    whole window ends on or before the installation date, since it can hold
    no data at all. A blank `start` or `installed` leaves the window as it
    is."""
    if not (start and installed):
        return start, end
    where = f"{label}: " if label else ""
    if end and end[:10] <= installed:
        warn(f"     ! {where}window {start[:10]} -> {end[:10]} ends before the installation "
             f"date {installed} (first day of the pilot period) -- there are no data")
    if start[:10] < installed:
        warn(f"     ! {where}start {start[:10]} is before the installation date {installed} "
             f"(first day of the pilot period) -- truncated to {installed}")
        return installed, end
    return start, end


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------
API_URL = BRIDGES_API_URL

# ---------------------------------------------------------------------------
# Region code prefixes recognised in code_names like "ΔΜΑ_ΒΕΘ15α_Γ002".
# Used only as a fallback: if the API returns 404 for such a name, retry
# without the prefix (e.g. "ΒΕΘ15α_Γ002") since some bridges are stored in
# the API without the region prefix.
# ---------------------------------------------------------------------------
KNOWN_REGION_CODES = {
    "ΑΤΤ", "ΚΜΑ", "ΘΕΣ", "ΣΤΕ", "ΙΟΝ", "ΠΕΛ", "ΑΜΘ", "ΒΟΑ", "ΚΡ", "ΝΟΑ",
    "ΔΜΑ", "ΔΕ", "ΗΠΕ",
}

RESENSYS_LOGIN_URL = PORTAL_LOGIN_URL
RESENSYS_REGISTRATION_URL = PORTAL_REGISTRATION_URL


# ---------------------------------------------------------------------------
# Credentials: environment, then the project's secrets/.env. Never
# hardcode them here. (TER keeps its .env in from_BridgeReport_Codebase/
# secrets and loads it into the environment itself before this import.)
# ---------------------------------------------------------------------------
# This module is a copy in <project>/bridge_common; files it looks for by
# path belong to the project, one folder up.
_HERE = Path(__file__).resolve().parent
PROJECT_DIR = _HERE.parent if _HERE.name == "bridge_common" else _HERE
_resensys_env = PROJECT_DIR / "secrets" / ".env"


def _load_env_file(path: Path) -> None:
    """Load KEY=VALUE lines from `path` without overriding the environment."""
    if not path.exists():
        return
    try:
        from dotenv import load_dotenv
        load_dotenv(path)
        return
    except ImportError:
        pass
    try:
        text = path.read_text(encoding="utf-8")
    except OSError:
        return
    for line in text.splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key = key.strip()
        if key.startswith("export "):
            key = key[len("export "):].strip()
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]
        if key:
            os.environ.setdefault(key, value)


_load_env_file(_resensys_env)

#: Read at import time for callers that inspect them; resensys_login() and
#: get_site_name() re-resolve at call time (see _credentials), so an
#: environment set, or a module attribute patched, after import is honoured.
RESENSYS_USERNAME = os.getenv("RESENSYS_USERNAME", "")
RESENSYS_PASSWORD = os.getenv("RESENSYS_PASSWORD", "")


def _credentials(username: str | None = None,
                 password: str | None = None) -> tuple[str, str]:
    """Explicit argument, else this module's attribute, else the environment."""
    if username is None:
        username = RESENSYS_USERNAME or os.getenv("RESENSYS_USERNAME", "")
    if password is None:
        password = RESENSYS_PASSWORD or os.getenv("RESENSYS_PASSWORD", "")
    return username, password


# ---------------------------------------------------------------------------
# Paced portal requests
# ---------------------------------------------------------------------------
_BROWSER_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
               "(KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36")


def _quiet_insecure_warnings() -> None:
    try:
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    except Exception:  # pragma: no cover
        pass


def _portal_request(session: requests.Session, method: str, url: str,
                    **kwargs: Any) -> requests.Response:
    """One Resensys portal request under the shared limiter (slot, gap,
    circuit breaker). verify=False: the portal's certificate chain does
    not validate from every client machine."""
    kwargs.setdefault("verify", False)
    _rate.acquire_slot()
    try:
        _rate.wait_for_gap()
        return session.request(method, url, **kwargs)
    finally:
        _rate.release_slot()


# ---------------------------------------------------------------------------
# Data fetching
# ---------------------------------------------------------------------------
def _strip_region_prefix(code_name: str) -> str | None:
    """'ΔΜΑ_ΒΕΘ15α_Γ002' -> 'ΒΕΘ15α_Γ002' when the prefix is a known region
    code, else None."""
    parts = code_name.split("_")
    if len(parts) >= 2 and parts[0] in KNOWN_REGION_CODES:
        return "_".join(parts[1:])
    return None


def fetch_bridge(code_name: str, timeout: int = 30) -> Dict[str, Any]:
    """Call the bridge API and return parsed JSON.

    If the API returns 404 and the code_name starts with a known region
    code prefix (e.g. "ΔΜΑ_ΒΕΘ15α_Γ002"), retry without the prefix
    (e.g. "ΒΕΘ15α_Γ002") since some bridges are stored that way. The
    fallback is accepted only when its payload holds at least one region
    and every region carries the requested region code.

    Applies MANUAL_MONTHLY_DATE_OVERRIDES to sensor Monthly_1_Date_Start
    and MANUAL_PILOT_DATE_OVERRIDES to Pilot_Date_Start / Pilot_Date_Finish
    before returning, so downstream consumers see the corrected dates.
    """
    # Our corrected copy of the database first (bridges_source: the Globiled
    # API's dates are damaged since late October 2026); the overrides below
    # still apply on top of it.
    import bridges_source
    corrected = bridges_source.query(code_name=code_name)
    if corrected is not None:
        _apply_monthly_date_overrides(corrected, code_name)
        _apply_pilot_date_overrides(corrected, code_name)
        return corrected
    if bridges_source.use_corrected():
        print(f"     ! {code_name} is not in the corrected bridge database — fetched from Globiled")

    resp = requests.get(API_URL, params={"code_name": code_name}, timeout=timeout)

    if resp.status_code == 404:
        fallback_name = _strip_region_prefix(code_name)
        if fallback_name:
            region_code = code_name.split("_")[0]
            print(f"     ! 404 for {code_name} - retrying without region prefix: {fallback_name}")
            fallback_resp = requests.get(API_URL, params={"code_name": fallback_name}, timeout=timeout)
            if fallback_resp.status_code == 200:
                data_fb = fallback_resp.json()
                regions = data_fb.get("regions", []) if isinstance(data_fb, dict) else []
                region_ok = bool(regions) and all(
                    region.get("region_code") == region_code for region in regions
                )
                if region_ok:
                    print(f"     [OK] fallback matched region {region_code} for {code_name}")
                    resp = fallback_resp

    resp.raise_for_status()
    data = resp.json()
    _apply_monthly_date_overrides(data, code_name)
    _apply_pilot_date_overrides(data, code_name)
    return data


def fetch_site_ids(code_name: str, timeout: int = 30) -> list[str]:
    """Call the bridge API and extract all site_id values from the 'sites' array."""
    data = fetch_bridge(code_name, timeout=timeout)
    sites = data.get("sites", [])
    return [s["site_id"] for s in sites if "site_id" in s]


def resensys_login(
    username: str | None = None,
    password: str | None = None,
    timeout: int = 30,
    max_attempts: int = 3,
) -> tuple[requests.Session, str]:
    """Full login to Resensys: GET login page for CSRF, POST credentials,
    return (session, csrftoken).

    `username` / `password` default to RESENSYS_USERNAME / RESENSYS_PASSWORD
    from the environment or secrets/.env. Missing credentials raise
    RuntimeError before any request is made.

    Retries a server failure (5xx, timeout, dropped connection) up to
    `max_attempts` times with jittered exponential back-off (or the
    server's Retry-After), capped at api_rate_limiter.MAX_BACKOFF_SECONDS.
    A 4xx is raised at once: it is about the request, not the server.
    note_gave_up() is called exactly once, when the last attempt fails on
    a server error.
    """
    username, password = _credentials(username, password)
    if not username or not password:
        raise RuntimeError(
            "Resensys portal credentials are not set: define RESENSYS_USERNAME and "
            f"RESENSYS_PASSWORD in the environment or in {_resensys_env}"
        )
    _quiet_insecure_warnings()
    max_attempts = max(1, int(max_attempts))

    for attempt in range(1, max_attempts + 1):
        try:
            session = requests.Session()
            session.headers.update({"User-Agent": _BROWSER_UA})
            # Step 1: follow the 301 redirect to get csrftoken cookie
            r0 = _portal_request(session, "GET", RESENSYS_LOGIN_URL,
                                 timeout=timeout, allow_redirects=True)
            r0.raise_for_status()
            csrftoken_cookie = session.cookies.get("csrftoken", "")
            # Extract csrfmiddlewaretoken from form HTML (different from cookie value)
            m = re.search(r'name="csrfmiddlewaretoken"\s+value="([^"]+)"', r0.text)
            csrf_form_token = m.group(1) if m else csrftoken_cookie
            # Step 2: POST to /login/ using form token
            login_post_url = f"{PORTAL_LOGIN_URL}/"
            r1 = _portal_request(
                session, "POST", login_post_url,
                data={"username": username, "password": password,
                      "csrfmiddlewaretoken": csrf_form_token, "next": "/"},
                headers={"X-CSRFToken": csrf_form_token, "Referer": RESENSYS_LOGIN_URL},
                timeout=timeout,
                allow_redirects=True,
            )
            r1.raise_for_status()
            _rate.note_success()
            print(f"     [debug] login response status: {r1.status_code}")
            # Cookie NAMES only: the values are session secrets.
            print(f"     [debug] login cookies: {sorted(session.cookies.keys())}")
            csrftoken = session.cookies.get("csrftoken", csrf_form_token)
            return session, csrftoken
        except Exception as e:
            if _rate.is_client_error(e):
                print(f"     [debug] login rejected (client error, not retried): {e}")
                raise
            _rate.note_server_failure()
            if attempt < max_attempts:
                delay = _rate.retry_after_seconds(e)
                if delay is None:
                    delay = (2 ** (attempt - 1)) * random.uniform(0.5, 1.5)
                delay = min(delay, _rate.MAX_BACKOFF_SECONDS)
                print(f"     [debug] login attempt {attempt}/{max_attempts} failed: {e}, "
                      f"retrying in {delay:.1f}s...")
                time.sleep(delay)
            else:
                print(f"     [debug] login POST exception: {e}")
                note_gave_up()  # the portal could not be reached: a batch run retries the bridge later
                raise
    raise RuntimeError("resensys_login: no attempt made")  # pragma: no cover


def get_site_name(
    session: requests.Session,
    csrftoken: str,
    site_id: str,
    username: str | None = None,
    timeout: int = 30,
) -> Dict[str, Any]:
    """POST to Resensys ajax/getSiteName/ and return parsed JSON."""
    username, _ = _credentials(username, "")
    _quiet_insecure_warnings()
    try:
        r = _portal_request(
            session, "POST", PORTAL_SITENAME_URL,
            data={"username": username, "SID": site_id},
            headers={
                "X-CSRFToken": csrftoken,
                "X-Requested-With": "XMLHttpRequest",
                "Referer": portal_graph_referer(site_id),
            },
            timeout=timeout,
        )
        r.raise_for_status()
    except Exception as e:
        if not _rate.is_client_error(e):
            _rate.note_server_failure()
        raise
    _rate.note_success()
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


def _bridge_codes(bridge: Dict[str, Any]) -> set[str]:
    """Every identifier a bridge entry may be named by, upper-cased."""
    info = bridge.get("bridge_info") or {}
    codes = set()
    for value in (bridge.get("code_name"), info.get("code_name"), info.get("Code_name"),
                  bridge.get("location")):
        if value:
            codes.add(str(value).strip().upper())
    return codes


def _select_bridge(data: Dict[str, Any], code_name: str | None) -> Dict[str, Any] | None:
    """The bridge entry of a regions->bridges payload to flatten.

    No `code_name`: the first bridge (the historical behaviour). With one:
    the bridge whose code matches it, with or without a known region
    prefix. When nothing matches, a payload holding a single bridge still
    yields it (the API was queried by that name); a multi-bridge payload
    yields None rather than some other structure's data.
    """
    bridges = [b for region in data.get("regions", []) or []
               for b in (region.get("bridges", []) or []) if isinstance(b, dict)]
    if not bridges:
        return None
    if not code_name:
        return bridges[0]
    wanted = {code_name.strip().upper()}
    stripped = _strip_region_prefix(code_name.strip())
    if stripped:
        wanted.add(stripped.upper())
    for bridge in bridges:
        if _bridge_codes(bridge) & wanted:
            return bridge
    if len(bridges) == 1:
        return bridges[0]
    print(f"     ! build_tag_map: no bridge named {code_name} among {len(bridges)} in the "
          f"payload -- bridge tags left empty")
    return None


def build_tag_map(data: Dict[str, Any], code_name: str | None = None) -> Dict[str, str]:
    """Flatten the API response into a flat {UPPERCASE_TAG: str} mapping.

    Rules:
      - Top-level scalar keys -> {KEY}
      - `bridge_info` keys exposed both as {KEY} and {BRIDGE_INFO_KEY}
      - Nested dicts flattened with `_` separator
      - Lists stored as JSON under their key (available for custom use)

    Args:
        data: API response JSON.
        code_name: Optional bridge code_name to select from a multi-bridge
            response. If omitted, the first bridge is used (backward
            compatible with the one-argument call form).
    """
    tags: Dict[str, str] = {}

    # Handle new API structure: regions->bridges->bridge_info
    # Extract the selected bridge from the nested structure if present
    if "regions" in data and "bridge_info" not in data:
        bridge = _select_bridge(data, code_name)
        if bridge is not None:
            data = {**data, **bridge}
            if bridge.get("bridge_info") is None and "location" in bridge:
                # bridge_info is null: map location to BRIDGE_INFO_NAME for compatibility
                data["BRIDGE_INFO_NAME"] = bridge["location"]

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
