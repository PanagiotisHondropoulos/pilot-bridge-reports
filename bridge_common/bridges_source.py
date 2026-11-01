"""Where bridge data comes from: our corrected database or Globiled's server.

Since late October 2026 the Globiled Bridges API returns damaged data (day
and month swapped in thousands of dates, Greek letters in sensor codes, ...;
see bridges_db/README.md). bridges_db/bridges_db.json is that data repaired.
Every reader of the Bridges API asks `query()` first:

    data = bridges_source.query(code_name="ΑΜΘ_006_ΑΜΑ")
    if data is None:
        data = <the HTTP request it always made>

`query()` answers, in the API's own layout (regions -> bridges -> sites ->
sensors), when the source is the corrected database (the default) and the
database holds what was asked for; otherwise it returns None and the caller
goes to the server as before. So a bridge Globiled added after the last
rebuild of the database still comes from the server.

The choice: environment variable BRIDGES_DATA_SOURCE = "corrected" (default)
or "globiled". The GUI sets it from Settings ▸ Δεδομένα γεφυρών, so the
reports it runs follow it; a generator run on its own uses the default.
BRIDGES_DB_PATH points at another database file; otherwise it is found next
to the projects (75 Software/bridge_common/bridges_db/bridges_db.json) or,
in the packaged app, inside the bundle.
"""
from __future__ import annotations

import copy
import json
import os
import sys
import threading
from pathlib import Path

SOURCE_ENV = "BRIDGES_DATA_SOURCE"
DB_ENV = "BRIDGES_DB_PATH"
CORRECTED = "corrected"
GLOBILED = "globiled"
LABELS = {CORRECTED: "Διορθωμένη βάση", GLOBILED: "Server Globiled"}

_LATIN_TO_GREEK = str.maketrans("ABEZHIKMNOPTYXo", "ΑΒΕΖΗΙΚΜΝΟΡΤΥΧο")
_lock = threading.Lock()
_cache: dict = {"key": None, "data": None}


def source() -> str:
    """"corrected" unless BRIDGES_DATA_SOURCE says "globiled"."""
    return GLOBILED if os.getenv(SOURCE_ENV, "").strip().lower() == GLOBILED else CORRECTED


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


def query(code_name: str | None = None, region_code: str | None = None) -> dict | None:
    """The API's answer to ?code_name=…&region_code=… from the corrected
    database, or None (source is Globiled, no database, or nothing matches)."""
    if not use_corrected():
        return None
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


def describe() -> str:
    """One line for a log: which source, and which database file."""
    if not use_corrected():
        return f"bridge data: {LABELS[GLOBILED]}"
    path = db_path()
    if path is None:
        return f"bridge data: {LABELS[CORRECTED]} not found — {LABELS[GLOBILED]} used"
    built = ((load() or {}).get("_meta") or {}).get("built_at", "?")
    return f"bridge data: {LABELS[CORRECTED]} (built {built}, {path})"
