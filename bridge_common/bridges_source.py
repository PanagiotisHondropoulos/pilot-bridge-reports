"""Where bridge data comes from: Globiled's server, read with a small repair.

Every reader of the Bridges API asks `query()` first:

    data = bridges_source.query(code_name="ΑΜΘ_006_ΑΜΑ")
    if data is None:
        data = <the HTTP request it always made>

Since 30/11/2026 `query()` reads the Globiled Bridges API itself and repairs
what is still wrong in it while reading (`clean()`: Greek look-alike letters
in the Latin sensor codes and in NO / YES / OK / UP / DOWN). The server's
October 2026 damage (day and month swapped in thousands of dates) was fixed by
Globiled in November, so the frozen copy we read from 01/11 to 30/11
(bridges_db/bridges_db.json) is no longer the first source: it went stale
(7 bridges and 1,141 values behind on 30/11).

The copy is now only the fallback: when the server cannot be reached (network
error, timeout, HTTP 5xx) `query()` answers from it and says so on stdout, so
a report made from it shows in its log that the bridge data may be old.
`query()` returns None when the server answered but has nothing for the
question (HTTP 4xx, no bridge): the caller then makes its own request, with
its own retries (e.g. the code without the region prefix).

BRIDGES_DATA_SOURCE = "corrected" still forces the old order (the database
first, the server not asked): Bimonthly's run_requested_reports.py uses it
with BRIDGES_DB_PATH to hand a run its own metadata file. The GUI no longer
sets it (Settings ▸ Bridge data was removed on 30/11/2026).
BRIDGES_DB_PATH points at another database file; otherwise it is found next
to the projects (75 Software/bridge_common/bridges_db/bridges_db.json) or,
in the packaged app, inside the bundle.
"""
from __future__ import annotations

import copy
import json
import os
import re
import sys
import threading
from pathlib import Path

SOURCE_ENV = "BRIDGES_DATA_SOURCE"
DB_ENV = "BRIDGES_DB_PATH"
CORRECTED = "corrected"
GLOBILED = "globiled"
LABELS = {CORRECTED: "corrected database", GLOBILED: "Globiled server"}
API_URL = "https://lms4.globiled.com/Bridges_api/bridges_api_new.php"
TIMEOUT_S = (10, 120)                       # connect, read (the whole list is ~6 MB)

_LATIN_TO_GREEK = str.maketrans("ABEZHIKMNOPTYXo", "ΑΒΕΖΗΙΚΜΝΟΡΤΥΧο")
# The same tables as bridges_db/build_bridges_db.py (rules R6 and R7).
_GREEK_TO_LATIN = str.maketrans("ΑΒΕΖΗΙΚΜΝΟΡΤΥΧαβεικνορτυχ", "ABEZHIKMNOPTYXaBeiKvopTuX")
_GREEK = re.compile(r"[\u0370-\u03ff\u1f00-\u1fff]")
_LATIN_CODE_FIELDS = ("Code_name", "paired_with")
_ENUM_FIELDS = {"paired": {"YES", "NO"}, "sensor_status": None, "position": {"UP", "DOWN"},
                "problems_e0": None, "problems_t0": None}
_lock = threading.Lock()
_cache: dict = {"key": None, "data": None}


def source() -> str:
    """"globiled" (the server, repaired while read) unless BRIDGES_DATA_SOURCE
    says "corrected" (the database file first, the server not asked)."""
    return CORRECTED if os.getenv(SOURCE_ENV, "").strip().lower() == CORRECTED else GLOBILED


def use_corrected() -> bool:
    return source() == CORRECTED


def db_path() -> Path | None:
    """The database file, or None when there is none to be found."""
    env = os.getenv(DB_ENV, "").strip()
    candidates = [Path(env)] if env else []
    bundle = getattr(sys, "_MEIPASS", None)
    if bundle:
        candidates.append(Path(bundle) / "bridges_db" / "bridges_db.json")
    for parent in Path(__file__).resolve().parents:
        candidates.append(parent / "bridge_common" / "bridges_db" / "bridges_db.json")
        candidates.append(parent / "bridges_db" / "bridges_db.json")
    return next((p for p in candidates if p.is_file()), None)


def load() -> dict | None:
    """The whole database (parsed once per file version), or None."""
    path = db_path()
    if path is None:
        return None
    try:
        stat = path.stat()
        key = (str(path), stat.st_mtime_ns, stat.st_size)
    except OSError:
        return None
    with _lock:
        if _cache["key"] != key:
            try:
                _cache["data"] = json.loads(path.read_text(encoding="utf-8"))
                _cache["key"] = key
            except (OSError, ValueError):
                return None
        return _cache["data"]


def norm_code(code) -> str:
    """One spelling for comparing codes: Greek letters, no spaces, '-' as '_'."""
    return str(code or "").upper().translate(_LATIN_TO_GREEK).replace(" ", "").replace("-", "_")


_DID = re.compile(r"[0-9A-Fa-f]{2}(-[0-9A-Fa-f]{2}){3}")
_reported_dids: set = set()


def _clean_device_id(sensor: dict, bridge) -> int:
    """A Resensys device ID is four hex pairs, "15-03-68-03". One mistyped with
    its eight digits intact ("15-0360-67") is rewritten; anything else that is
    not an ID ("cc") is emptied, so every program treats the sensor as having
    no device ID instead of asking the data server for an ID it refuses
    (HTTP 400 "Invalid DID", which leaves the report not issued). Each case
    is printed once per run."""
    v = sensor.get("device_id")
    if not isinstance(v, str) or not v.strip() or _DID.fullmatch(v.strip()):
        return 0
    digits = re.sub(r"[^0-9A-Fa-f]", "", v)
    fixed = "-".join(digits[i:i + 2] for i in range(0, 8, 2)) if len(digits) == 8 else None
    key = (bridge, sensor.get("Code_name"), v)
    if key not in _reported_dids:
        _reported_dids.add(key)
        print(f"  ! Bridges API: {bridge} {sensor.get('Code_name')}: device_id {v!r} is not a "
              f"device ID; " + (f"read as {fixed}" if fixed else "the sensor is treated as having none"))
    sensor["device_id"] = fixed
    return 1


def clean(data: dict | None) -> int:
    """Repair a Bridges API answer in place; returns how many values changed.
    Greek look-alike letters become Latin in the sensor codes (Code_name,
    paired_with) and in the enumerations (paired, position, sensor_status,
    problems_e0 / problems_t0), under the conditions of rules R6 and R7 of
    bridges_db/build_bridges_db.py: only when the whole value turns Latin,
    for an enumeration only when it holds no lower-case Greek and the result
    is one of its allowed words."""
    changed = 0
    for rg in (data or {}).get("regions") or []:
        for br in rg.get("bridges") or []:
            for site in br.get("sites") or []:
                for z in site.get("sensors") or []:
                    if not isinstance(z, dict):
                        continue
                    changed += _clean_device_id(z, br.get("code_name"))
                    for f in _LATIN_CODE_FIELDS:
                        v = z.get(f)
                        if isinstance(v, str) and _GREEK.search(v):
                            latin = v.translate(_GREEK_TO_LATIN)
                            if not _GREEK.search(latin):
                                z[f] = latin
                                changed += 1
                    for f, allowed in _ENUM_FIELDS.items():
                        v = z.get(f)
                        if isinstance(v, str) and _GREEK.search(v) and not re.search(r"[α-ωά-ώ]", v):
                            latin = v.translate(_GREEK_TO_LATIN)
                            if not _GREEK.search(latin) and (allowed is None or latin in allowed):
                                z[f] = latin
                                changed += 1
    return changed


def _from_database(code_name: str | None, region_code: str | None) -> dict | None:
    """The API's answer to ?code_name=…&region_code=… from the database file,
    or None (no database, or nothing matches)."""
    db = load()
    if not db:
        return None
    want_code = norm_code(code_name) if code_name else None
    want_region = norm_code(region_code) if region_code else None
    regions = []
    for rg in db.get("regions", []):
        if want_region and norm_code(rg.get("region_code")) != want_region:
            continue
        bridges = [b for b in rg.get("bridges", [])
                   if not want_code or norm_code(b.get("code_name")) == want_code]
        if bridges:
            regions.append(dict({k: v for k, v in rg.items() if k != "bridges"},
                                bridges=copy.deepcopy(bridges), bridge_count=len(bridges)))
    if not regions:
        return None
    return {"region_count": len(regions),
            "total_bridges": sum(len(r["bridges"]) for r in regions),
            "filters": {"code_name": code_name, "region_code": region_code},
            "source": "bridges_db",
            "built_at": (db.get("_meta") or {}).get("built_at"),
            "regions": regions}


def _from_server(code_name: str | None, region_code: str | None):
    """(answer, reachable). answer: the repaired API answer, or None when the
    server has nothing for the question. reachable is False on a network
    error, a timeout, HTTP 5xx or an answer that is not the API's JSON."""
    import requests
    params = {k: v for k, v in (("code_name", code_name), ("region_code", region_code)) if v}
    try:
        resp = requests.get(API_URL, params=params, timeout=TIMEOUT_S)
    except requests.RequestException:
        return None, False
    if resp.status_code >= 500:
        return None, False
    if resp.status_code != 200:
        return None, True
    try:
        data = resp.json()
    except ValueError:
        return None, False
    if not isinstance(data, dict) or not any(rg.get("bridges") for rg in data.get("regions") or []
                                             if isinstance(rg, dict)):
        return None, True
    clean(data)
    return data, True


def query(code_name: str | None = None, region_code: str | None = None) -> dict | None:
    """The Bridges API's answer to ?code_name=…&region_code=…: from the
    server, repaired (clean); from the database file when the server cannot
    be reached. None when the server has nothing for the question, or when it
    cannot be reached and the file has nothing either: the caller then makes
    its own request. With BRIDGES_DATA_SOURCE=corrected: from the database
    file only (None when it has nothing)."""
    if use_corrected():
        return _from_database(code_name, region_code)
    data, reachable = _from_server(code_name, region_code)
    if data is not None or reachable:
        return data
    data = _from_database(code_name, region_code)
    what = code_name or region_code or "all bridges"
    if data is None:
        print(f"     ! Globiled server not reachable and no local copy for {what}")
        return None
    data["source"] = "bridges_db (Globiled server not reachable)"
    print(f"     ! Globiled server not reachable: bridge data of {what} read from the local copy "
          f"of {data.get('built_at') or '?'} (it may be out of date)")
    return data


def describe() -> str:
    """One line for a log: which source, and which database file."""
    path = db_path()
    if not use_corrected():
        built = ((load() or {}).get("_meta") or {}).get("built_at", "?") if path else None
        return (f"bridge data: {LABELS[GLOBILED]}"
                + (f" (local copy of {built} when it cannot be reached)" if path else ""))
    if path is None:
        return f"bridge data: {LABELS[CORRECTED]} not found"
    built = ((load() or {}).get("_meta") or {}).get("built_at", "?")
    return f"bridge data: {LABELS[CORRECTED]} (built {built}, {path})"
