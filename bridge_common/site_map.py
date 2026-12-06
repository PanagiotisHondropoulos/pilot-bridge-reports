"""Which Resensys site holds a sensor's data on given days.

Resensys stores every measurement under a (site ID, device ID) pair. The
report programs take both from the Globiled Bridges API, and for some
sensors the Bridges API names a site that does not hold the data: an old
registration, a gateway the sensor has since left, or a mistyped site. The
download then comes back empty and the report says the gauge did not record
although it did (Tsavli, 04/12/2026, point 3: ΑΜΘ_014_ΝΕΣ under 52-76, data
under 54-49; ΣΤΕ_029_ΕΥΗ 55-96 / 55-93; ΚΜΑ_028_ΟΡΜ 51-75 / 51-29).

`site_map.json` (beside this file) lists, for every device the Resensys
registry holds under more than one site or under a site other than the
Bridges API's, the days on which each of its sites recorded. It is built by
`bridges_db/build_site_map.py` (registry + one cheap daily-resolution probe
per site); rebuild it to take in later moves.

    sid = site_map.resolve(sid, did, start, end, name="AMT-NEST-SG-01")

returns the site with the most recorded days in [start, end); the site it
was given when that one has as many (or the device is not in the map, or no
site recorded in the window). A window that lies after the map's last day
goes to the site that recorded last; one before its first day is left
alone. Without a window, the site that recorded last. Every change is
printed once per run, so a report's log says where its data came from.

Callers ask once per request; resensys_v3 asks once per 12-day block, so a
sensor that moved site in the middle of a period is read from each site for
the days it was there.

BRIDGES_SITE_MAP=off turns the correction off; BRIDGES_SITE_MAP_PATH points
at another map file.
"""
from __future__ import annotations

import json
import os
import sys
import threading
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

ENV_SWITCH = "BRIDGES_SITE_MAP"
ENV_PATH = "BRIDGES_SITE_MAP_PATH"
FILE_NAME = "site_map.json"

_lock = threading.Lock()
_cache: dict | None = None
_reported: set = set()


def enabled() -> bool:
    return os.getenv(ENV_SWITCH, "").strip().lower() not in ("off", "0", "no", "false")


def map_path() -> Path | None:
    env = os.getenv(ENV_PATH, "").strip()
    candidates = [Path(env)] if env else []
    candidates.append(Path(__file__).resolve().parent / FILE_NAME)
    bundle = getattr(sys, "_MEIPASS", None)
    if bundle:
        candidates += [Path(bundle) / FILE_NAME, Path(bundle) / "bridge_common" / FILE_NAME]
    for parent in Path(__file__).resolve().parents:
        candidates.append(parent / "bridge_common" / FILE_NAME)
    return next((p for p in candidates if p.is_file()), None)


def _load() -> dict:
    """{"meta": {...}, "devices": {did: {sid: [(first, last), ...]}}}, dates as
    date objects; empty when there is no map or it cannot be read."""
    global _cache
    with _lock:
        if _cache is not None:
            return _cache
        out = {"meta": {}, "devices": {}}
        path = map_path()
        if path is not None:
            try:
                raw = json.loads(path.read_text(encoding="utf-8"))
                out["meta"] = raw.get("_meta") or {}
                for did, sites in (raw.get("devices") or {}).items():
                    out["devices"][did] = {
                        sid: [(date.fromisoformat(a), date.fromisoformat(b)) for a, b in runs]
                        for sid, runs in sites.items()}
                for key in ("first_day", "last_day"):
                    if out["meta"].get(key):
                        out["meta"][key] = date.fromisoformat(out["meta"][key])
            except (OSError, ValueError, TypeError) as exc:
                print(f"  ! site map {path} not read ({exc}); sites are taken as given")
                out = {"meta": {}, "devices": {}}
        _cache = out
        return out


def _day(value) -> date | None:
    """A UTC calendar day from a unix time, a datetime (aware: converted to
    UTC; naive: taken as written), a date, or a 'YYYY-MM-DD[ ...]' string."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        if value.tzinfo is not None:
            value = value.astimezone(timezone.utc)
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        return datetime.fromtimestamp(float(value), tz=timezone.utc).date()
    if hasattr(value, "to_pydatetime"):            # pandas Timestamp
        return _day(value.to_pydatetime())
    try:
        return date.fromisoformat(str(value).strip()[:10])
    except ValueError:
        return None


def _days_in(runs, a: date, b: date) -> int:
    """Recorded days of `runs` in [a, b)."""
    n = 0
    for first, last in runs:
        lo, hi = max(first, a), min(last, b - timedelta(days=1))
        if hi >= lo:
            n += (hi - lo).days + 1
    return n


def _last_day(runs) -> date | None:
    return max((last for _, last in runs), default=None)


def resolve(sid, did, start=None, end=None, name=None) -> str:
    """The site to ask for device `did` over [start, end); see the module
    docstring. Never raises: on any doubt it returns `sid` unchanged."""
    try:
        if not enabled() or not did:
            return sid
        m = _load()
        sites = m["devices"].get(str(did).strip())
        if not sites:
            return sid
        a, b = _day(start), _day(end)
        if a is not None and b is not None and b <= a:
            b = a + timedelta(days=1)
        last_map_day = m["meta"].get("last_day")
        first_map_day = m["meta"].get("first_day")
        if a is None or b is None or (last_map_day and a > last_map_day):
            choice = _latest(sid, sites)
        elif first_map_day and b <= first_map_day:
            return sid
        else:
            counts = {s: _days_in(runs, a, b) for s, runs in sites.items()}
            best = max(counts.values(), default=0)
            if best == 0 or counts.get(sid, 0) >= best:
                return sid
            tied = [s for s, n in counts.items() if n == best]
            choice = max(tied, key=lambda s: _last_day(sites[s]) or date.min)
        if choice and choice != sid:
            key = (str(did), str(sid), choice)
            if key not in _reported:
                _reported.add(key)
                label = f"{name} " if name else ""
                print(f"  ! Site: {label}DID {did}: data under site {choice}, not {sid} "
                      f"(Bridges API); read from {choice}"
                      + (f" for {a:%d/%m/%Y}–{b - timedelta(days=1):%d/%m/%Y}" if a and b else ""))
            return choice
        return sid
    except Exception:  # noqa: BLE001 - a lookup must never stop a report
        return sid


def may_differ(sid, did) -> bool:
    """Whether resolve() can answer another site than `sid` for `did` on some
    days: a cache keyed by device alone (Monthly's) keys these devices apart,
    so blocks cached empty from the wrong site are not served again."""
    try:
        if not enabled() or not did:
            return False
        sites = _load()["devices"].get(str(did).strip()) or {}
        return any(runs for s, runs in sites.items() if s != sid)
    except Exception:  # noqa: BLE001
        return False


def _latest(sid, sites) -> str:
    """The site that recorded last; `sid` when it is that site or nothing recorded."""
    last = {s: _last_day(runs) for s, runs in sites.items()}
    best = max((d for d in last.values() if d), default=None)
    if best is None or last.get(sid) == best:
        return sid
    return max((s for s, d in last.items() if d == best))


def describe() -> str:
    m = _load()
    if not enabled():
        return "site map: off"
    if not m["devices"]:
        return "site map: none"
    meta = m["meta"]
    return (f"site map: {len(m['devices'])} devices, recordings "
            f"{meta.get('first_day')}..{meta.get('last_day')} (built {meta.get('built', '?')})")
