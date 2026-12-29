"""
Unified Resensys API v3 data fetching, with a shared on-disk cache.

All sensor data (strain, temperature, acceleration, water level) goes through
this module. Uses the /data_acquire endpoint with API key auth (X-API-Key).

THIS FILE IS SHARED. The identical copy lives in GUI_Smart_Bridges and in the
Bimonthly (TQR) project, the same way strain_cleaning.py does. Keep it free of
anything project-specific: credentials and the cache location come in through
configure(), or -- when a resensys_credentials module is importable, as in
TQR -- are picked up from it automatically so TQR still runs on its own.

The cache
---------
Every request is split into fixed 12-day blocks on a global calendar grid
(multiples of 12 days since GRID_EPOCH, UTC), and each block is one file:

    <cache dir>/<sensor>_<YYYYMMDD>-<YYYYMMDD>_<component>.npz
    e.g.        AMT-ALYK-AC-01_20260401-20260412_HPA-Z.npz

That is the GUI's own chart naming convention, [sensor]_[period]_[signal],
applied at block granularity. The grid is what makes the cache shared: two
overlapping windows for the same sensor -- a two-month report window, the
year-long Δείκτης 2 reference window that precedes it, a Fetch & Plot of the
same days from the GUI -- all produce identical block files over the days they
share, so each block is downloaded once, by whichever project asks first.

A block is cached only once it can no longer change (its end is in the past),
so a half-full block is never served to a later caller. An empty block IS
cached (a sensor silent for those days stays silent) so it isn't re-requested
on every run. A block whose request failed is not cached, and is retried next
time. Sample_int is deliberately NOT part of the key: the API ignores it
(verified -- identical rows with and without it for DF=32000), so keying on it
would only split the cache between callers that happen to send it and callers
that don't.
"""
from __future__ import annotations

import json
import os
import random
import re
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import requests
import urllib3

import api_rate_limiter
try:  # which site holds a device's data on given days (bridge_common/site_map.py)
    import site_map as _site_map
except ImportError:  # pragma: no cover - a project without the map reads sites as given
    _site_map = None
try:  # the shared batch module; optional so this file still runs on its own
    from report_batch import note_gave_up as _note_gave_up
except ImportError:  # pragma: no cover
    def _note_gave_up() -> None:
        pass
from api_rate_limiter import (acquire_slot, note_server_failure, note_success, release_slot,
                              wait_for_gap)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
# Site-local time. Naive datetimes handed to fetch_data_v3 are interpreted in
# this zone -- explicitly, not as the running machine's local time, which is
# what datetime.timestamp() on a naive value silently does and which was only
# ever correct on a machine set to Athens time.
SITE_TZ_NAME = "Europe/Athens"

def _pilot_database():
    # This shared fetcher is also used in engines without pilot support.
    import sys
    pilot = sys.modules.get("pilot_measurements")
    return pilot.active_database() if pilot is not None else None


API_KEY = ""
API_V3_URL = ""
# The header the key is sent in. X-API-Key on both Greek servers; settable
# (configure, or RESENSYS_API_KEY_HEADER, which the GUI exports for report
# runs) because the GUI's Settings ▸ Server lets the second server name it.
API_KEY_HEADER = os.getenv("RESENSYS_API_KEY_HEADER", "").strip() or "X-API-Key"
# Additional API roots to try, in order, if API_V3_URL never produces a
# usable response for a block (timeouts, connection errors, 429, every
# 5xx -- see _fetch_block).
#
# DELIBERATELY EMPTY, AND NOTHING SHOULD FILL IT. Every project here
# targets the Greek deployment (greece-api.resensys.cloud) and must not
# fall back to another server when it fails, by instruction: "in all
# report files, always use the greek server ... do not switch to the
# other server when problems occur."
#
# The mechanism is kept rather than deleted because _fetch_block's
# retry/backoff logic is built around it, and because an empty list is
# exactly single-host behaviour. Passing something here again would mean
# a report could quietly be built from a different deployment's data, and
# would mask Greek-server outages that need to be seen and chased.
ALT_API_ROOTS: list[str] = []

#: Ask the server the way Resensys's own standalone fetcher does -- the
#: algorithm of api_data_acquire_standalone.py that Ephraim Bryski (Resensys)
#: sent on 29/05/2026: fixed chunks (10^6 s, 10^5 s for burst channels), one
#: plain JSON POST per chunk, a sleep BEFORE every request that doubles on
#: failure, ten attempts, one request at a time. It is the request FORMAT
#: and rhythm only: the block cache still serves what it has and stores what
#: this fetches (a block is fetched with it instead of with _fetch_block),
#: and the server and key are never changed by this switch. Pacing of the
#: normal fetcher is a separate setting (api_rate_limiter.configure). Set
#: through configure(), the GUI's Settings window ("Chunk signals for
#: fetching"), or RESENSYS_SIMPLE_FETCHER=1 in the environment, which is how
#: a report generator run from the GUI inherits it.
SIMPLE_FETCHER: bool = os.environ.get("RESENSYS_SIMPLE_FETCHER", "").strip() == "1"
SIMPLE_CHUNK_SECONDS = 10 ** 6
SIMPLE_CHUNK_SECONDS_BURSTY = 10 ** 5
SIMPLE_BURSTY_DFS = {"29600", "29700", "29800", "29900", "32800", "32900", "33000"}
SIMPLE_MAX_ATTEMPTS = 10

#: Download blocks in the server's binary format ("Mode": 2, an npz of
#: time/value arrays) instead of JSON. Measured on greece-api 27/09/2026:
#: a 12-day strain block took 1.2 s instead of 3.4 s and 0.17 MB instead of
#: 6.6 MB, with identical rows and values. The binary reply has no field
#: name, and the field name carries the unit ("Internal Temperature(F)"),
#: so a data format's FIRST block in a process is still fetched as JSON,
#: or its name is taken from a cached block, and binary is used after that.
#: Off: RESENSYS_BINARY=0 in the environment, or configure(binary=False).
BINARY_TRANSFER: bool = os.environ.get("RESENSYS_BINARY", "1").strip().lower() not in ("0", "false", "off", "no")
_FIELD_BY_DF: dict[str, str] = {}

#: How long the normal fetcher waits for the server to send (the first byte,
#: or the next one) before giving the request up and retrying it. It was
#: 120 s. Timed on the staging server on 12/11/2026, a block normally came
#: back in 2-6 s and the slowest that was not stalled took 28 s, while one
#: request sat for 114 s and held its whole download up: a request silent
#: for a minute is stalled, and asking again is quicker than waiting it out.
#: RESENSYS_READ_TIMEOUT in the environment sets another value.
try:
    READ_TIMEOUT_SECONDS = max(5.0, float(os.environ.get("RESENSYS_READ_TIMEOUT", "") or 60))
except ValueError:
    READ_TIMEOUT_SECONDS = 60.0

#: How many times one block waits out a 503/429 that carries Retry-After
#: before the wait counts as a failed attempt. Since 13/11/2026 the staging
#: server (Kostas Arvanitopoulos, Globiled) serves 4 jobs at a time for all
#: keys together, queues the rest, and answers a full queue with HTTP 503 +
#: "Retry-After: 3". That is "come back in 3 s", not a failure: it is waited
#: out exactly, does not double the backoff, does not count towards the
#: circuit breaker, and only after this many waits in a row (60 s at 3 s)
#: does it consume one of the block's attempts.
THROTTLE_WAITS_PER_ATTEMPT = int(os.environ.get("RESENSYS_THROTTLE_WAITS", "20"))

# Cooperative cancellation. None (the default) means "never cancel", so a
# caller that never sets this -- TQR's and Pilot's own command-line runs --
# behaves exactly as before this existed. The GUI sets it to its Break
# button's stop_event.is_set for the duration of a run: without it the only
# cancellation checks in the whole stack were BETWEEN series (signal_fetch)
# and BETWEEN bridges (the report adapters), so Break did nothing at all
# while a multi-block download was in flight -- which is most of a run.
#
# Checked before every block, before every retry attempt, and during the
# retry backoff, so the longest Break can take is the one HTTP response
# already on the wire (requests gives no way to abort that from outside).
CANCEL_CHECK = None


class FetchCancelled(BaseException):
    """Raised out of a fetch when CANCEL_CHECK says to stop.

    BaseException, not Exception, deliberately: every layer between here and
    the GUI wraps its work in `except Exception` to keep one bad sensor from
    killing a batch, and a cancellation caught by one of those would be
    logged as that sensor's failure and the run would carry on to the next
    one. Whoever starts a cancellable run therefore has to catch this by
    name -- main.py's worker and signal_fetch.fetch_signals both do.
    """


def set_cancel_check(fn) -> None:
    """Install (or clear, with None) the predicate asked "should I stop?".

    Call it with stop_event.is_set, not with the event. Always clear it in a
    finally: a stale check left pointing at a finished run's event would
    cancel the NEXT run before it started."""
    global CANCEL_CHECK
    CANCEL_CHECK = fn


def cancelled() -> bool:
    """Whether the caller has asked to stop. A check that itself raises is
    treated as "no": a broken predicate must not be able to abort a fetch."""
    fn = CANCEL_CHECK
    if fn is None:
        return False
    try:
        return bool(fn())
    except Exception:
        return False


def _raise_if_cancelled() -> None:
    if cancelled():
        raise FetchCancelled("cancelled by the caller")


def _interruptible_sleep(seconds: float, step: float = 0.25) -> None:
    """time.sleep in short steps, giving up early when cancelled -- the retry
    backoff reaches 30 s, and sleeping through it in one call is 30 s of a
    dead Break button."""
    deadline = time.monotonic() + max(0.0, seconds)
    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            return
        _raise_if_cancelled()
        time.sleep(min(step, remaining))


# An EMPTY DATA_CACHE_DIR in the environment counts as unset. os.getenv\
# returned "" for it, and Path("") is the working directory -- which is how\
# the frozen app once wrote sixteen cache blocks flat into the Executable\
# folder it was launched from, before the GUI had configured its cache.\
# This module is a copy in <project>/bridge_common; files it looks for by
# path belong to the project, one folder up.
_HERE = Path(__file__).resolve().parent
PROJECT_DIR = _HERE.parent if _HERE.name == "bridge_common" else _HERE


def _default_cache_dir() -> Path:
    """The block cache used when DATA_CACHE_DIR is not set.

    The Bimonthly project's output/cache when that project sits beside this
    one, as in the "75 Software" tree, so a command-line run of Pilot reads
    and writes the cache the GUI and Bimonthly use; before 25/12/2026 Pilot
    kept its own output/cache and downloaded again what the shared one held
    (2942 blocks, every one a duplicate). Bimonthly itself, and a project
    cloned alone, get their own output/cache as before. Never inside a
    frozen bundle, whose folders are deleted on exit: there the GUI sets
    the cache."""
    own = PROJECT_DIR / "output" / "cache"
    if getattr(sys, "frozen", False):
        return own
    shared = PROJECT_DIR.parent / "TQR" / "bimonthly-bridge-reports-main"
    try:
        if (shared / "main.py").is_file():
            return shared / "output" / "cache"
    except OSError:
        pass
    return own


DATA_CACHE_DIR = (os.getenv("DATA_CACHE_DIR") or "").strip() or str(_default_cache_dir())
DATA_CACHE_ENABLED = os.getenv("DATA_CACHE", "1").strip().lower() not in ("0", "false", "off", "no")
# Separate from DATA_CACHE_ENABLED (which governs writing -- and, since
# cache_path() returns None when it's off, reading too): this toggle alone
# governs whether a block already on disk is trusted and reused instead of
# re-fetched. Off means every block is downloaded fresh on every run (and,
# if DATA_CACHE_ENABLED is still on, the fresh copy overwrites the old
# file) -- the GUI's Settings ▸ "Check for cached results".
DATA_CACHE_CHECK_ENABLED = os.getenv("DATA_CACHE_CHECK", "1").strip().lower() not in ("0", "false", "off", "no")


def configure(api_key: str | None = None, api_root: str | None = None,
              cache_dir: str | os.PathLike | None = None,
              cache_enabled: bool | None = None,
              cache_check_enabled: bool | None = None,
              alt_api_roots: list[str] | None = None,
              simple_fetcher: bool | None = None,
              binary: bool | None = None,
              api_key_header: str | None = None) -> None:
    """Point this module at credentials and a cache directory.

    The GUI calls this with what its credentials.json holds and with TQR's
    cache directory (so the two projects share blocks); TQR needs no call
    because the resensys_credentials import below fills the same values.
    Any argument left None keeps the current value.

    alt_api_roots: hosts to fall back to if API_V3_URL itself fails on a
    block -- see ALT_API_ROOTS and _fetch_block. Entries that are blank
    are dropped; the list otherwise replaces whatever was set before
    (never merged), so a caller that wants to clear it passes []."""
    global API_KEY, API_V3_URL, DATA_CACHE_DIR, DATA_CACHE_ENABLED, DATA_CACHE_CHECK_ENABLED, ALT_API_ROOTS
    global SIMPLE_FETCHER, BINARY_TRANSFER, API_KEY_HEADER
    if api_key_header is not None and str(api_key_header).strip():
        API_KEY_HEADER = str(api_key_header).strip()
    if binary is not None:
        BINARY_TRANSFER = bool(binary)
    if simple_fetcher is not None:
        SIMPLE_FETCHER = bool(simple_fetcher)
    if api_key is not None:
        API_KEY = str(api_key).strip()
    if api_root is not None:
        API_V3_URL = str(api_root).strip().rstrip("/")
    if cache_dir is not None:
        DATA_CACHE_DIR = str(cache_dir)
    if cache_enabled is not None:
        DATA_CACHE_ENABLED = bool(cache_enabled)
    if alt_api_roots is not None:
        ALT_API_ROOTS = [str(r).strip().rstrip("/") for r in alt_api_roots if r and str(r).strip()]
    if cache_check_enabled is not None:
        DATA_CACHE_CHECK_ENABLED = bool(cache_check_enabled)


def _cache_read_allowed() -> bool:
    """Whether a block already on disk may be trusted and reused. Both
    flags: DATA_CACHE_ENABLED off means cache_path() returns None already
    (nothing to read); DATA_CACHE_CHECK_ENABLED off means "always fetch
    fresh" even though the file is right there."""
    return DATA_CACHE_ENABLED and DATA_CACHE_CHECK_ENABLED


def _candidate_api_roots() -> list[str]:
    """The API roots a block fetch tries, in order: API_V3_URL first, then
    each of ALT_API_ROOTS not already equal to it (deduped). Empty/blank
    entries are dropped. With ALT_API_ROOTS unset (the default) this is
    just [API_V3_URL], i.e. today's single-host behaviour exactly."""
    primary = (API_V3_URL or "").strip().rstrip("/")
    roots = [primary] if primary else []
    seen = set(roots)
    for r in ALT_API_ROOTS:
        r = (r or "").strip().rstrip("/")
        if r and r not in seen:
            seen.add(r)
            roots.append(r)
    return roots


# TQR: resensys_credentials reads GUI_Smart_Bridges/credentials.json (falling
# back to TQR's own .env). Optional so the identical file also imports inside
# the GUI, which has no such module and calls configure() instead.
try:  # pragma: no cover - depends on which project this copy lives in
    import resensys_credentials as _creds
    # No alt_api_roots: the Greek server is the only one this project
    # talks to, and a failure there must surface rather than be retried
    # against another deployment. See ALT_API_ROOTS above.
    configure(api_key=_creds.API_KEY, api_root=_creds.API_ROOT,
              alt_api_roots=[])
except ImportError:
    pass

# Quantity Data Format codes
DF_STRAIN_XX_HIGH_RATE = "32000"
DF_STRAIN_YY_HIGH_RATE = "32200"
DF_INTERNAL_TEMPERATURE = "3002"
DF_HPA_X = "32800"
DF_HPA_Y = "32900"
DF_HPA_Z = "33000"
DF_DISTANCE_S = "31300"
DF_DISTANCE_S_ALT = "35000"

# The [signal component] part of a cache file name, per DF code.
COMPONENT_FOR_DF = {
    DF_STRAIN_XX_HIGH_RATE: "Strain",
    DF_STRAIN_YY_HIGH_RATE: "Strain-YY",
    DF_INTERNAL_TEMPERATURE: "Temperature",
    DF_HPA_X: "HPA-X",
    DF_HPA_Y: "HPA-Y",
    DF_HPA_Z: "HPA-Z",
    DF_DISTANCE_S: "WaterLevel",
    DF_DISTANCE_S_ALT: "WaterLevel-alt",
}

# ---------------------------------------------------------------------------
# Block grid
# ---------------------------------------------------------------------------
BLOCK_DAYS = 12
BLOCK_SECONDS = BLOCK_DAYS * 86400
GRID_EPOCH = int(datetime(2020, 1, 1, tzinfo=timezone.utc).timestamp())


def _site_tz() -> ZoneInfo:
    try:
        return ZoneInfo(SITE_TZ_NAME)
    except Exception:
        return ZoneInfo("UTC")


def to_unix(value) -> float:
    """A datetime (naive = site-local) or pandas Timestamp -> unix seconds."""
    ts = pd.Timestamp(value)
    if ts.tzinfo is None:
        ts = ts.tz_localize(_site_tz())
    return float(ts.timestamp())


def block_range(start_unix: float, end_unix: float) -> list[tuple[int, int]]:
    """The (block_start, block_end) grid cells covering [start, end)."""
    first = GRID_EPOCH + ((int(start_unix) - GRID_EPOCH) // BLOCK_SECONDS) * BLOCK_SECONDS
    starts = range(first, int(end_unix), BLOCK_SECONDS)
    return [(s, s + BLOCK_SECONDS) for s in starts]


def _safe_token(text: str) -> str:
    return re.sub(r"[^\w\-.]", "_", str(text).strip()) or "unknown"


def _cache_directory() -> Path:
    database = _pilot_database()
    if database is not None:
        return database.cache_directory
    import hashlib
    endpoint = hashlib.sha256(API_V3_URL.rstrip("/").encode()).hexdigest()[:16]
    return Path(DATA_CACHE_DIR) / f"api-{endpoint}"


def cache_path(sensor_name: str | None, sid: str, did: str, df_code: str,
               block_start: int, block_end: int) -> Path | None:
    """<sensor>_<YYYYMMDD>-<YYYYMMDD>_<component>.npz, or None if the cache is
    off. The second date is the block's LAST day (inclusive), matching how a
    period reads on a chart; the exact bounds are stored inside the file."""
    if not DATA_CACHE_ENABLED:
        return None
    sensor = _safe_token(sensor_name or f"{sid}_{did}")
    component = _safe_token(COMPONENT_FOR_DF.get(str(df_code), f"DF{df_code}"))
    d0 = datetime.fromtimestamp(block_start, tz=timezone.utc).strftime("%Y%m%d")
    d1 = datetime.fromtimestamp(block_end - 1, tz=timezone.utc).strftime("%Y%m%d")
    database = _pilot_database()
    if database is not None:
        sensor = f"{sensor}.source-{_safe_token(sid)}-{_safe_token(did)}"
    return _cache_directory() / f"{sensor}_{d0}-{d1}_{component}.npz"


def block_site(sid: str, did: str, sensor_name: str | None, block_start: int,
               block_end: int) -> tuple[str, str | None]:
    """(site to ask, name for the cache file) for one block.

    The Bridges API's site is not always the one Resensys holds the data
    under (site_map.py). The site is chosen per block, so a sensor that moved
    gateway mid-period is read from each site for its own days. A block read
    from another site is cached as "<sensor>.site<SID>": the cache is keyed by
    sensor name, and the empty blocks already cached under the plain name
    (from the wrong site) must not be served for it."""
    if _site_map is None:
        return sid, sensor_name
    site = _site_map.resolve(sid, did, block_start, block_end, name=sensor_name)
    if site == sid:
        return sid, sensor_name
    return site, f"{sensor_name or f'{sid}_{did}'}.site{site}"


def _normalise_times(rows: list) -> list:
    """Bring every row's timestamp to Unix SECONDS, whatever unit it came in.

    Two units besides seconds reach us from /data_acquire:
      * milliseconds (> 1e12), on some channels;
      * seconds × 1e-9 (< 1e7), on the water-level distance channels
        Distance1-S / Distance2-S / Distance_Avr-S (DF 350xx) -- the same
        instant that the device's own Volt-x (DF 22002) reports as
        1789862620 arrives there as 1.78986262 (checked 25/09/2026 on
        AMT-STAV-WL-01). Read as seconds it is 1 January 1970, so every
        water-level sample fell outside the requested window and was
        trimmed away: all 49 TQR issues of 24/09/2026 with a WL sensor said
        «δεν ανακτήθηκαν δεδομένα στάθμης ύδατος».
    Applied to fresh responses AND to cached blocks, so blocks already
    written with the scaled times are repaired on read. The 1e-9 form keeps
    8 decimals, i.e. ~10 s resolution -- ample for a 6-minute channel.
    """
    if not rows:
        return rows
    top = max(r[0] for r in rows)
    if top > 1e12:
        return [[t / 1000.0, v] for t, v in rows]
    if 0 < top < 1e7:
        return [[t * 1e9, v] for t, v in rows]
    return rows


def _read_block(path: Path) -> tuple[list, str] | None:
    """(rows, value_field) from a cached block, or None if unreadable."""
    try:
        with np.load(path, allow_pickle=False) as npz:
            t = npz["t"]
            v = npz["v"]
            field = str(npz["value_field"]) if "value_field" in npz.files else ""
    except Exception:
        return None
    df_code = _df_from_block_path(path)
    if field and df_code:
        _FIELD_BY_DF.setdefault(df_code, field)
    return _normalise_times([[float(a), float(b)] for a, b in zip(t, v)]), field


def _df_from_block_path(path: Path) -> str:
    """The DF code a cached block holds, read back from cache_path()'s
    naming, "<sensor>_<d0>-<d1>_<component>.npz"; "" if unknown."""
    component = Path(path).stem.rsplit("_", 1)[-1]
    for df_code, name in COMPONENT_FOR_DF.items():
        if _safe_token(name) == component:
            return str(df_code)
    return component[2:] if component.startswith("DF") and component[2:].isdigit() else ""


def _rows_from_binary(content: bytes) -> list:
    """Rows from a "Mode": 2 reply: an npz with 'time' and 'value' arrays.
    allow_pickle=False, so the object-dtype npz the server has answered
    with while "Database is temporarily busy" raises here and the attempt
    is retried like any other failure, instead of being taken as data."""
    from io import BytesIO
    with np.load(BytesIO(content), allow_pickle=False) as npz:
        t = np.asarray(npz["time"], dtype=float)
        v = np.asarray(npz["value"], dtype=float)
    return _normalise_times(np.column_stack((t, v)).tolist()) if len(t) else []


def _write_block(path: Path, rows: list, value_field: str) -> None:
    """Write via a staging file then rename, so a reader never sees a
    half-written block. The staging name must END in .npz: savez appends
    the suffix to any name that lacks it, which turned "x.npz.tmp" into
    "x.npz.tmp.npz" and made the rename fail on every block."""
    arr = np.asarray(rows, dtype=float).reshape(-1, 2)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.stem + ".tmp.npz")
    np.savez_compressed(tmp, t=arr[:, 0], v=arr[:, 1], value_field=np.array(value_field))
    os.replace(tmp, path)


def coverage(sid: str, did: str, df_code: str, start_time, end_time,
             sensor_name: str | None = None) -> tuple[int, int]:
    """(blocks needed, blocks already on disk) for one request -- what a
    prefetch pass reports, and what a caller can use to decide whether a
    fetch would touch the network at all."""
    blocks = block_range(to_unix(start_time), to_unix(end_time))
    cached = 0
    if _cache_read_allowed():
        for b0, b1 in blocks:
            site, name = block_site(sid, did, sensor_name, b0, b1)
            p = cache_path(name, site, did, df_code, b0, b1)
            if p is not None and p.exists():
                cached += 1
    return len(blocks), cached


# ---------------------------------------------------------------------------
# HTTP session, unit handling
# ---------------------------------------------------------------------------
_http_session: requests.Session | None = None


def _get_session() -> requests.Session:
    global _http_session
    if _http_session is None:
        _http_session = requests.Session()
        _http_session.verify = False
    return _http_session


def response_value_field(df: pd.DataFrame) -> str:
    """The API's own name for the value column of a fetched frame, e.g.
    "Internal Temperature(F)" or "Strain-xx-high_rate(us)". fetch_data_v3
    renames the column to a plain "value" but stashes the original here, so
    unit handling can read the server's answer instead of inferring one."""
    return str(df.attrs.get("value_field", "")) if hasattr(df, "attrs") else ""


def _detect_and_convert_celsius(df: pd.DataFrame, sensor_name: str = "",
                                value_field: str | None = None) -> tuple[pd.DataFrame, str]:
    """Convert a temperature frame to Celsius, using the unit the API declares.

    DF=3002 answers in Fahrenheit, in a field literally named
    "Internal Temperature(F)", whatever unit the request asks for. So the unit
    is never guessed from the numbers: it is read off the field name. Returns
    (converted_df, unit_label) where unit_label is the unit the data ARRIVED in.
    """
    if df.empty:
        return df, "C"
    field = value_field if value_field is not None else response_value_field(df)
    if not field:
        if sensor_name:
            print(f"      ! Temperature unit not declared by the API for {sensor_name}; "
                  f"leaving values unchanged.")
        return df, "C"
    unit = field[field.rfind("(") + 1:field.rfind(")")].strip().upper() if "(" in field else ""
    if unit == "F":
        df = df.copy()
        df["value"] = (df["value"].astype(float) - 32.0) * 5.0 / 9.0
        if sensor_name:
            print(f"      Temperature reported as {field}; converting to C: "
                  f"{df['value'].min():.1f} – {df['value'].max():.1f}.")
        return df, "F"
    if unit == "K":
        df = df.copy()
        df["value"] = df["value"].astype(float) - 273.15
        return df, "K"
    return df, "C"


def _unix_to_api_datetime(unix_timestamp: float) -> str:
    return datetime.fromtimestamp(unix_timestamp, tz=timezone.utc).strftime("%Y-%m-%d %H:%M:%S")


# ---------------------------------------------------------------------------
# In-process memo of assembled results
# ---------------------------------------------------------------------------
# The disk cache saves the network, not the work: a two-month HPA-Z record is
# millions of rows, and one report asks for the same record two or three
# times. Small and FIFO on purpose -- each entry can be tens of MB.
_RESULT_MEMO_MAX = 12
_result_memo: dict[tuple, pd.DataFrame] = {}
_result_memo_lock = threading.Lock()

# A report must distinguish a failed download (including 403) from a
# successful empty response. Monotonic and process-wide, like report_batch's
# gave-up counter, so failures in prefetch/section worker threads are visible.
_fetch_failure_count = 0
_fetch_failure_lock = threading.Lock()


def fetch_failure_count() -> int:
    """Number of failed blocks, including client errors, in this process."""
    with _fetch_failure_lock:
        return _fetch_failure_count


def _note_fetch_failures(count: int) -> None:
    global _fetch_failure_count
    with _fetch_failure_lock:
        _fetch_failure_count += count


def _memo_get(key: tuple) -> pd.DataFrame | None:
    with _result_memo_lock:
        df = _result_memo.get(key)
    return None if df is None else df.copy()


def _memo_put(key: tuple, df: pd.DataFrame) -> None:
    with _result_memo_lock:
        if key in _result_memo:
            return
        while len(_result_memo) >= _RESULT_MEMO_MAX:
            _result_memo.pop(next(iter(_result_memo)))
        _result_memo[key] = df.copy()


# ---------------------------------------------------------------------------
# Fetching
# ---------------------------------------------------------------------------
def _retry_after_seconds(exc) -> float | None:
    """Seconds the server asked us to wait, from a Retry-After header.

    Both header forms are accepted -- a number of seconds and an HTTP-date.
    Returns None when there is no response, no header, an unparseable one, or
    a date already in the past, so the caller keeps its own backoff. A
    positive delay is floored at 1 s.
    """
    resp = getattr(exc, "response", None)
    headers = getattr(resp, "headers", None) or {}
    raw = headers.get("Retry-After")
    if raw is None:
        return None
    raw = str(raw).strip()
    try:
        seconds = float(raw)
    except ValueError:
        try:
            when = parsedate_to_datetime(raw)
        except (TypeError, ValueError):
            return None
        if when is None:
            return None
        if when.tzinfo is None:
            when = when.replace(tzinfo=timezone.utc)
        seconds = (when - datetime.now(timezone.utc)).total_seconds()
    if seconds <= 0:
        return None
    return max(1.0, seconds)


def _request_id(resp) -> str:
    """The server's X-Request-ID, for Globiled to match against its logs
    (asked for on 13/11/2026 with the time, parameters and HTTP code of
    any failed request); '' when absent."""
    headers = getattr(resp, "headers", None) or {}
    return str(headers.get("X-Request-ID") or headers.get("X-Request-Id") or "").strip()


def _explain_4xx(status: int) -> str:
    """What a client error from /data_acquire means since 13/11/2026."""
    if status == 404:
        return "the SID/DID pair is not registered on the server"
    if status == 400:
        return "the request was malformed (parameters)"
    if status in (401, 403):
        return "the API key was refused"
    return "the request was refused"


#: A grid block whose request times out is asked for again in pieces of this
#: length. The server answers a day of high-rate acceleration in seconds and
#: cannot answer twelve days of it within READ_TIMEOUT_SECONDS (ΔΕ_006 and
#: ΚΡ_001, 16-25/12/2026: every 12-day request timed out, every one-day and
#: three-day request for the same span answered).
SPLIT_PIECE_SECONDS = 86400
#: Read timeouts on a whole block before it is split.
SPLIT_AFTER_TIMEOUTS = 2

_split_state = threading.local()


def _fetch_block_in_pieces(session, urls, headers, sid, did, df_code, b0, b1, downsample,
                           max_attempts, base_sleep, window=None) -> tuple[list, str, bool, bool]:
    """The block [b0, b1] as consecutive SPLIT_PIECE_SECONDS requests, joined.
    Returns (rows, field, failed, whole). One piece that fails fails the block.

    `window` = (start, end) of what the caller asked for: pieces of the grid
    block that lie wholly outside it are not requested, and `whole` is then
    False so that the block is not cached as if it were complete. The first
    and last grid block reach up to twelve days outside the window, and the
    one hour the server cannot answer may be out there (ΔΕ_006: 19/07/2025
    07:00-08:00 UTC, two days before its Pilot period)."""
    rows: list = []
    prev: list = []
    field = ""
    whole = True
    start = b0
    while start < b1:
        _raise_if_cancelled()
        end = min(start + SPLIT_PIECE_SECONDS, b1)
        if window is not None and (end <= window[0] or start >= window[1]):
            whole = False
            start = end
            continue
        part, part_field, failed = _fetch_block(session, urls, headers, sid, did, df_code,
                                                start, end, downsample, max_attempts, base_sleep)
        if failed:
            return [], "", True, False
        field = field or part_field
        if rows:
            # the row on a piece boundary comes with both pieces
            last = max(r[0] for r in rows[-len(prev):]) if prev else rows[-1][0]
            part = [r for r in part if r[0] > last]
        rows.extend(part)
        prev = part or prev
        start = end
    return rows, field, False, whole


def _fetch_block(session, urls: list[str], headers: dict, sid: str, did: str, df_code: str,
                 block_start: int, block_end: int, downsample: str | None,
                 max_attempts: int, base_sleep: float,
                 split_on_timeouts: int = 0) -> tuple[list, str, bool]:
    """POST one grid block with retries, trying each of `urls` in turn --
    the primary API root first, then any configured alternate (see
    ALT_API_ROOTS/configure) -- when the one before it never produced a
    usable response. Returns (rows, value_field, failed).

    A 4xx from ANY host ends the whole attempt right there, on that
    host's own answer: the REQUEST is what's wrong (bad SID/DID/DF), not
    which server is answering it, so trying another host would only cost
    it an identical bad request. Only a host that never produces a usable
    response at all -- timeouts, connection errors, 429, every 5xx,
    exhausting max_attempts -- is the "server failure" worth falling back
    from; `urls` is a single entry, `[API_V3_URL + "/data_acquire"]`,
    whenever no alternate host is configured, so this is exactly the old
    single-host behaviour in that case.

    `failed` is True when the block must not be cached: every host's
    retries exhausted, or a client error. A client error is not "no data"
    -- it is left uncached and counted so the next run retries it. 429 is
    the server asking us to slow down and is retried like a 5xx.

    `split_on_timeouts` > 0: after that many read timeouts (not
    necessarily in a row: a 503 between two of them is the same overloaded
    request) the attempt ends at once, marked for _fetch_block_guarded to
    ask for the same span in smaller pieces (see SPLIT_PIECE_SECONDS). An
    attempt that ends with even one timeout is marked the same way.
    Nothing is counted as given up here in those cases.
    """
    _split_state.timed_out = False
    timeouts = 0
    payload = {
        "SID": sid,
        "DID": did,
        "DF": df_code,
        "T_start": _unix_to_api_datetime(block_start),
        "T_end": _unix_to_api_datetime(block_end),
        "Raw_values": 0,
    }
    if downsample:
        payload["Sample_int"] = downsample
    database = _pilot_database()
    if database is not None:
        _raise_if_cancelled()
        try:
            rows, field = _rows_from_response(database.acquire(payload))
        except RuntimeError as error:
            print(f"      ! {error}")
            return [], "", True
        return rows, field, False

    known_field = _FIELD_BY_DF.get(str(df_code), "")
    use_binary = BINARY_TRANSFER and bool(known_field)
    if use_binary:
        payload["Mode"] = 2

    last_exc: Exception | None = None
    for host_idx, url in enumerate(urls):
        # Spend the full retry budget only on the LAST host. A host that is
        # simply broken -- greece-api's /data_acquire has been answering an
        # instant server-side HTTP 500 for weeks -- otherwise costs every
        # block ~31 s of exponential backoff (1+2+4+8+16) before the
        # fallback host is even tried, turning a working alternate into a
        # fetch that crawls. Two attempts is enough to ride out a blip;
        # anything more durable than that is what the alternate is FOR.
        # With one host (no alternates configured) this is unchanged.
        attempts_here = max_attempts if host_idx == len(urls) - 1 else min(2, max_attempts)
        sleep_time = base_sleep
        attempt = 0
        throttled = 0  # consecutive Retry-After waits (see THROTTLE_WAITS_PER_ATTEMPT)
        while attempt < attempts_here:
            _raise_if_cancelled()
            acquire_slot()
            try:
                wait_for_gap()
                resp = session.post(url, json=payload, headers=headers,
                                    timeout=(10, READ_TIMEOUT_SECONDS))
                if resp.status_code == 204:
                    note_success()
                    return [], "", False
                if resp.status_code in (429, 502, 503, 504):
                    raise requests.HTTPError(f"{resp.status_code} Server Error", response=resp)
                if 400 <= resp.status_code < 500:
                    rid = _request_id(resp)
                    print(f"      ! data_acquire HTTP {resp.status_code}: {_explain_4xx(resp.status_code)} "
                          f"(SID={sid}, DID={did}, DF={df_code}, {payload['T_start']} -> {payload['T_end']}, "
                          f"host={url}{', X-Request-ID=' + rid if rid else ''}): {resp.text[:200]}")
                    return [], "", True
                resp.raise_for_status()
                if use_binary:
                    rows = _rows_from_binary(resp.content)
                    note_success()
                    return rows, known_field, False
                rows, field = _rows_from_response(resp.json())
                note_success()
                if field:
                    _FIELD_BY_DF.setdefault(str(df_code), field)
                return rows, field, False
            except FetchCancelled:
                raise
            except Exception as exc:
                last_exc = exc
                status = getattr(getattr(exc, "response", None), "status_code", None)
                if isinstance(exc, requests.exceptions.Timeout):
                    timeouts += 1
                if split_on_timeouts and timeouts >= split_on_timeouts:
                    note_server_failure()
                    _split_state.timed_out = True
                    return [], "", True
                retry_after = _retry_after_seconds(exc) if status in (429, 503) else None
                if retry_after is not None and throttled < THROTTLE_WAITS_PER_ATTEMPT:
                    # The server's queue is full and it said when to come
                    # back: wait exactly that (a little jitter so the
                    # in-flight requests do not all return in the same
                    # instant), keep the backoff where it is, do not touch
                    # the breaker, and do not spend an attempt.
                    throttled += 1
                    _interruptible_sleep(min(retry_after + random.uniform(0.0, 0.5), 300.0))
                    continue
                throttled = 0
                client_error = (isinstance(exc, requests.HTTPError)
                                and status is not None and 400 <= status < 500)
                if not client_error:
                    note_server_failure()
                attempt += 1
                if attempt < attempts_here:
                    jittered = sleep_time * random.uniform(0.5, 1.5)
                    if retry_after is not None:
                        delay = min(max(jittered, retry_after), 300.0)
                    else:
                        delay = min(jittered, 30.0)
                    _interruptible_sleep(delay)
                    sleep_time *= 2
            finally:
                release_slot()
        if host_idx < len(urls) - 1:
            print(f"      ! {url} failed after {attempts_here} attempts ({last_exc}); "
                  f"trying alternate host {urls[host_idx + 1]} (SID={sid}, DID={did}, DF={df_code})")
    if split_on_timeouts and timeouts:
        _split_state.timed_out = True
        return [], "", True
    hosts_tried = f"{len(urls)} host(s)" if len(urls) > 1 else "1 host"
    rid = _request_id(getattr(last_exc, "response", None))
    print(f"      ! data_acquire failed on {hosts_tried} after {max_attempts} attempts each "
          f"(SID={sid}, DID={did}, DF={df_code}, {payload['T_start']} -> {payload['T_end']}"
          f"{', X-Request-ID=' + rid if rid else ''}, {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}): {last_exc}")
    # The server could not serve this block (a 4xx returned above, never
    # here): tell a batch run, which sets the bridge aside and redoes it
    # once the others are done (report_batch.run_with_deferral).
    _note_gave_up()
    return [], "", True


def _rows_from_response(body) -> tuple[list, str]:
    """Normalise the API's response into ([[unix_seconds, value], ...],
    value_field). Rows arrive either as {key: {"Time": t, "<Quantity(unit)>":
    v}} or as [[t, v], ...]; timestamps may be seconds or milliseconds."""
    raw = list(body.values()) if isinstance(body, dict) else list(body or [])
    if not raw:
        return [], ""
    sample = raw[0]
    rows: list[list[float]] = []
    field = ""
    if isinstance(sample, dict):
        time_key = next((k for k in sample if str(k).lower() == "time"), None)
        field = next((k for k in sample if str(k).lower() != "time"), "") or ""
        if not time_key or not field:
            return [], ""
        for r in raw:
            try:
                rows.append([float(r[time_key]), float(r[field])])
            except (KeyError, TypeError, ValueError):
                continue
    else:
        for r in raw:
            try:
                rows.append([float(r[0]), float(r[1])])
            except (IndexError, TypeError, ValueError):
                continue
    return _normalise_times(rows), str(field)


# One lock per cache file, so two concurrent callers wanting the same block
# (a report's two overlapping windows for the same sensor -- the two-month
# report window and the Δείκτης 2 reference window share blocks -- or a GUI
# Fetch alongside a report) download it ONCE: the second waits, then finds
# the block on disk. Never pruned; it holds one small lock per distinct
# block this process has fetched.
_inflight_guard = threading.Lock()
_inflight: dict[Path, threading.Lock] = {}


def _fetch_block_guarded(session, urls, headers, sid, did, df_code, b0, b1, downsample,
                         max_attempts, base_sleep, path, now_unix, window=None):
    """_fetch_block plus the cache write, under the block's in-process
    lock: re-checks the disk after acquiring it (when cache reads are
    allowed -- see _cache_read_allowed), so a block another thread just
    finished is read back instead of requested again. `urls`: see
    _fetch_block -- the primary API root plus any configured alternates."""
    _raise_if_cancelled()
    lock = None
    if path is not None:
        with _inflight_guard:
            lock = _inflight.setdefault(path, threading.Lock())
        lock.acquire()
    try:
        if _cache_read_allowed() and path is not None and path.exists():
            loaded = _read_block(path)
            if loaded is not None:
                rows, field = loaded
                return rows, field, False
        splittable = (b1 - b0) > SPLIT_PIECE_SECONDS
        rows, field, failed = _fetch_block(session, urls, headers, sid, did, df_code,
                                           b0, b1, downsample, max_attempts, base_sleep,
                                           split_on_timeouts=SPLIT_AFTER_TIMEOUTS if splittable else 0)
        if failed and splittable and getattr(_split_state, "timed_out", False):
            print(f"      ! data_acquire timed out for the whole block; "
                  f"asking again in {SPLIT_PIECE_SECONDS // 3600} h pieces (SID={sid}, DID={did}, DF={df_code}, "
                  f"{_unix_to_api_datetime(b0)} -> {_unix_to_api_datetime(b1)})")
            rows, field, failed, whole = _fetch_block_in_pieces(
                session, urls, headers, sid, did, df_code, b0, b1, downsample,
                max_attempts, base_sleep, window=window)
            if not whole:
                path = None  # only the pieces inside the window were asked for
        if path is not None and not failed and b1 <= now_unix:
            try:
                _write_block(path, rows, field)
            except Exception as exc:
                print(f"      ! block cache write failed ({path}): {exc}")
        return rows, field, failed
    finally:
        if lock is not None:
            lock.release()


def fetch_data_v3(
    sid: str,
    did: str,
    df_code: str,
    start_time,
    end_time,
    downsample: str | None = None,
    max_attempts: int = 6,
    base_sleep: float = 1.0,
    sensor_name: str | None = None,
) -> pd.DataFrame | None:
    """Fetch a time series from Resensys API v3 /data_acquire, through the
    shared block cache.

    start_time/end_time: datetimes (naive = site-local, see SITE_TZ_NAME) or
    pandas Timestamps. sensor_name names the cache files ([sensor]_...); it
    falls back to "<SID>_<DID>". Returns a DataFrame [timestamp (UTC), value]
    trimmed to the requested window, with the server's own value field name
    in df.attrs["value_field"]; None when there is no data.
    """
    database = _pilot_database()
    if database is None and (not API_KEY or not API_V3_URL):
        print("      ! Resensys API key / root not configured; cannot fetch data")
        _note_fetch_failures(1)
        return None

    _raise_if_cancelled()
    start_unix, end_unix = to_unix(start_time), to_unix(end_time)
    memo_key = (API_V3_URL, sid, did, str(df_code), int(start_unix), int(end_unix))
    if database is not None:
        memo_key = (str(database.cache_directory), *memo_key)
    memo = _memo_get(memo_key)
    if memo is not None:
        return memo

    now_unix = time.time()
    blocks = block_range(start_unix, end_unix)

    # Serve what the disk cache has; queue the rest.
    block_rows: list[list | None] = [None] * len(blocks)
    fields: list[str] = []
    pending: list[tuple[int, int, int, Path | None, str]] = []
    read_allowed = _cache_read_allowed()
    for i, (b0, b1) in enumerate(blocks):
        site, name = block_site(sid, did, sensor_name, b0, b1)
        path = cache_path(name, site, did, df_code, b0, b1)
        if read_allowed and path is not None and path.exists():
            loaded = _read_block(path)
            if loaded is not None:
                block_rows[i], field = loaded
                if field:
                    fields.append(field)
                continue
        pending.append((i, b0, b1, path, site))

    failed_blocks = 0
    if pending and SIMPLE_FETCHER and database is None:
        # Resensys's chunked, paced fetcher, one block after another; a
        # block it cannot get after its ten attempts is left uncached and
        # counted, exactly like a failed block of the normal path.
        for i, b0, b1, path, site in pending:
            _raise_if_cancelled()
            try:
                rows, field = simple_fetch(site, did, str(df_code), b0, b1, downsample)
            except FetchCancelled:
                raise
            except Exception as exc:  # noqa: BLE001 - reported, then the next block
                print(f"      ! {exc}")
                failed_blocks += 1
                block_rows[i] = []
                continue
            block_rows[i] = rows
            if field:
                fields.append(field)
            if path is not None and b1 <= now_unix:
                _write_block(path, rows, field)
        pending = []
    if pending:
        session = _get_session() if database is None else None
        urls = [f"{root}/data_acquire" for root in _candidate_api_roots()] if database is None else []
        headers = {API_KEY_HEADER: API_KEY, "Content-Type": "application/json"} if database is None else {}
        workers = 1 if database is not None else max(1, min(len(pending), api_rate_limiter.MAX_CONCURRENT_REQUESTS))
        with ThreadPoolExecutor(max_workers=workers, thread_name_prefix="block") as pool:
            futures = {
                pool.submit(_fetch_block_guarded, session, urls, headers, site, did, str(df_code),
                            b0, b1, downsample, max_attempts, base_sleep, path, now_unix,
                            (start_unix, end_unix)): i
                for i, b0, b1, path, site in pending
            }
            try:
                for future in as_completed(futures):
                    i = futures[future]
                    rows, field, failed = future.result()
                    if failed:
                        failed_blocks += 1
                    block_rows[i] = rows
                    if field:
                        fields.append(field)
            except FetchCancelled:
                # Drop what has not started; the handful already on the wire
                # finish on their own (shutdown waits for them) and their
                # blocks are still written to the cache, so nothing that was
                # paid for is thrown away.
                pool.shutdown(wait=False, cancel_futures=True)
                raise

    all_rows: list = []
    for rows in block_rows:
        if rows:
            all_rows.extend(rows)
    if failed_blocks:
        _note_fetch_failures(failed_blocks)
        print(f"      ! {failed_blocks} block(s) failed (SID={sid}, DID={did}, DF={df_code}) — "
              f"failed blocks are not cached and will be retried on the next run")
    if not all_rows:
        return None

    df = _frame_from_rows(all_rows, fields[0] if fields else "", start_unix, end_unix)
    if df is None:
        return None
    if not failed_blocks:
        _memo_put(memo_key, df)
    return df


def _frame_from_rows(rows: list, field: str, start_unix: float, end_unix: float) -> pd.DataFrame | None:
    """fetch_data_v3's result shape from raw [unix, value] rows: sorted,
    NaN-free, trimmed to [start, end] (the grid-aligned first and last block
    reach outside it, and callers slice by calendar day), the server's value
    field name in df.attrs["value_field"]. None when nothing is left."""
    if not rows:
        return None
    arr = np.asarray(rows, dtype=float)
    df = pd.DataFrame({
        "timestamp": pd.to_datetime(arr[:, 0], unit="s", utc=True).astype("datetime64[ns, UTC]"),
        "value": arr[:, 1],
    }).dropna().sort_values("timestamp", kind="stable")
    # A reading exactly on a block boundary is returned by BOTH blocks (the
    # server includes T_start and T_end), so it would appear twice; seen on
    # a strain gauge 27/09/2026. Only exact repeats, same time and value.
    df = df.drop_duplicates(["timestamp", "value"]).reset_index(drop=True)
    lower = pd.Timestamp(start_unix, unit="s", tz="UTC")
    upper = pd.Timestamp(end_unix, unit="s", tz="UTC")
    df = df[(df["timestamp"] >= lower) & (df["timestamp"] <= upper)].reset_index(drop=True)
    if df.empty:
        return None
    df.attrs["value_field"] = field or ""
    return df


def simple_fetch(sid: str, did: str, df_code: str, start_unix: float, end_unix: float,
                 downsample: str | None = None) -> tuple[list, str]:
    """Resensys's reference fetcher (see SIMPLE_FETCHER), against the ONE
    configured API root. Returns (rows, value_field) like _rows_from_response.

    Faithful to api_data_acquire_standalone.py in what the server sees --
    chunking, payload, pacing, retry count -- and different only where the
    script would exit the process: a chunk that fails every attempt raises,
    so the caller's own error handling reports it. The Break button is
    honoured between requests."""
    roots = _candidate_api_roots()
    if not roots:
        raise RuntimeError("Resensys API root not configured")
    url = f"{roots[0]}/data_acquire"
    headers = {API_KEY_HEADER: API_KEY}
    chunk = SIMPLE_CHUNK_SECONDS_BURSTY if str(df_code) in SIMPLE_BURSTY_DFS else SIMPLE_CHUNK_SECONDS
    rows_all: list = []
    field_all = ""
    for chunk_start in range(int(start_unix), int(end_unix), chunk):
        chunk_end = chunk_start + chunk
        payload = {
            "SID": sid,
            "DID": did,
            "DF": str(df_code),
            "T_start": _unix_to_api_datetime(chunk_start),
            "T_end": _unix_to_api_datetime(chunk_end),
            "Raw_values": 0,
        }
        if downsample:
            payload["Sample_int"] = downsample
        n_attempts = 0
        sleep_time = 1.0
        while True:
            # Up front, so the server is never hit more than once a second
            # even when nothing fails -- that is the script's pacing.
            _interruptible_sleep(sleep_time)
            sleep_time *= 2
            try:
                resp = requests.post(url, json=payload, headers=headers, timeout=(10, 120))
                resp.raise_for_status()
                break
            except FetchCancelled:
                raise
            except Exception as exc:  # noqa: BLE001 - the script catches everything too
                n_attempts += 1
                print(f"      ! simple fetcher: data_acquire error (SID={sid}, DID={did}, DF={df_code}, "
                      f"attempt {n_attempts}/{SIMPLE_MAX_ATTEMPTS}): {exc}")
                if n_attempts >= SIMPLE_MAX_ATTEMPTS:
                    _note_gave_up()
                    raise RuntimeError(
                        f"simple fetcher: data_acquire failed {SIMPLE_MAX_ATTEMPTS} times "
                        f"(SID={sid}, DID={did}, DF={df_code}, chunk {payload['T_start']} -> "
                        f"{payload['T_end']}): {exc}") from exc
        if resp.status_code == 204:
            continue
        rows, field = _rows_from_response(resp.json())
        rows_all.extend(rows)
        field_all = field_all or field
    # Only what was asked for. The chunks are the script's fixed length, so
    # the last one runs past end_unix and the server answers with up to a
    # chunk of the NEXT block as well; returned as they came, those rows were
    # written into this block's cache file -- about twice its samples, the
    # second half belonging to its neighbour (04/10/2026: 184 of the 283
    # blocks written in one night, and a Pilot chart that failed on the
    # doubled series). The requests themselves are unchanged.
    lo, hi = float(start_unix), float(end_unix)
    rows_all = [row for row in rows_all if lo <= row[0] <= hi]
    return rows_all, field_all


def cached_paths(sensor_name: str, df_code: str) -> list[Path]:
    """Every cached block file already on disk for (sensor_name, df_code),
    oldest first -- purely a filename glob (see cache_path: a block's
    name only ever encodes the sensor and the DF's component, never
    sid/did), so this needs no device lookup and touches no network.
    Empty when the cache is off, the directory doesn't exist yet, or
    nothing has ever been cached for this sensor+DF."""
    if not DATA_CACHE_ENABLED:
        return []
    cache_dir = _cache_directory()
    if not cache_dir.is_dir():
        return []
    sensor = _safe_token(sensor_name or "")
    component = _safe_token(COMPONENT_FOR_DF.get(str(df_code), f"DF{df_code}"))
    if _pilot_database() is not None:
        direct = cache_dir.glob(f"{sensor}.source-*_*_{component}.npz")
        mapped = cache_dir.glob(f"{sensor}.site*.source-*_*_{component}.npz")
        return sorted(set(direct) | set(mapped))
    return sorted(cache_dir.glob(f"{sensor}_*_{component}.npz"))


def load_cached(sensor_name: str, df_code: str) -> pd.DataFrame | None:
    """Whatever is already cached for (sensor_name, df_code), stitched
    together into one DataFrame in fetch_data_v3's own shape
    ("timestamp", "value", df.attrs["value_field"]) -- but with NO
    coverage check and NO network call: purely the union of whatever
    blocks happen to already be on disk, over whatever span THEY cover
    (which may be narrower, wider, or full of gaps relative to any
    particular start/end a caller has in mind -- this doesn't take one).
    None when nothing at all is cached for this sensor+DF.

    The read counterpart to fetch_data_v3's write side, for a caller
    that wants to show what's already downloaded without waiting on
    (or triggering) any network activity -- see the GUI's Load from
    cache action (signal_fetch.fetch_signals(cache_only=True) ->
    main.py's PipelinePanel._start_load_from_cache).
    """
    all_rows: list = []
    fields: list[str] = []
    for path in cached_paths(sensor_name, df_code):
        loaded = _read_block(path)
        if loaded is None:
            continue
        rows, field = loaded
        if rows:
            all_rows.extend(rows)
        if field:
            fields.append(field)
    if not all_rows:
        return None

    arr = np.asarray(all_rows, dtype=float)
    df = pd.DataFrame({
        "timestamp": pd.to_datetime(arr[:, 0], unit="s", utc=True).astype("datetime64[ns, UTC]"),
        "value": arr[:, 1],
    }).dropna().drop_duplicates(subset="timestamp").sort_values("timestamp").reset_index(drop=True)
    if df.empty:
        return None
    df.attrs["value_field"] = fields[0] if fields else ""
    return df


def fetch_temperature_v3(sid: str, did: str, start_time, end_time,
                         sensor_name: str | None = None) -> pd.DataFrame | None:
    """Shortcut for internal temperature (DF=3002)."""
    return fetch_data_v3(sid, did, DF_INTERNAL_TEMPERATURE, start_time, end_time,
                         sensor_name=sensor_name)


def fetch_strain_v3(sid: str, did: str, start_time, end_time,
                    sensor_name: str | None = None) -> pd.DataFrame | None:
    """Shortcut for strain XX high-rate (DF=32000)."""
    return fetch_data_v3(sid, did, DF_STRAIN_XX_HIGH_RATE, start_time, end_time,
                         sensor_name=sensor_name)


def fetch_accel_v3(sid: str, did: str, axis: str, start_time, end_time,
                   sensor_name: str | None = None) -> pd.DataFrame | None:
    """Shortcut for acceleration per axis (HPA-X/Y/Z -> its own DF code)."""
    df_map = {"HPA-X": DF_HPA_X, "HPA-Y": DF_HPA_Y, "HPA-Z": DF_HPA_Z}
    df_code = df_map.get(str(axis).strip().upper(), DF_HPA_Z)
    return fetch_data_v3(sid, did, df_code, start_time, end_time, downsample="H1",
                         sensor_name=sensor_name)


HPA_AXIS_DF = {"HPA-X": DF_HPA_X, "HPA-Y": DF_HPA_Y, "HPA-Z": DF_HPA_Z}


def fetch_response(sid: str, did: str, df_code: str, t_start, t_end,
                   downsample: str | None = None,
                   sensor_name: str | None = None) -> dict:
    """fetch_data_v3, returned in the shape of the server's own reply.

    For callers written against the raw /data_acquire JSON (the Pilot
    project's parsers): {"0": {"Time": <unix s>, <value field>: v}, ...},
    or {"ok": False, "empty": True} when there is no data. Goes through the
    block cache, pacing and give-up accounting like every other fetch here.

    t_start/t_end: 'YYYY-MM-DD HH:MM:SS' strings or datetimes, in SITE-LOCAL
    time (Europe/Athens), as a report period is written. The raw API reads
    T_start/T_end as UTC, so a caller that sent local times straight to it
    was asking for a window 2-3 h late; this converts them.

    An acceleration axis name ("HPA-X"/"HPA-Y"/"HPA-Z") is accepted for
    df_code. The server ignores the "Q" field: DF 33000 with Q=HPA-X answers
    Z-axis data (verified 2026-09-27), so each axis needs its own DF code.
    """
    df_code = HPA_AXIS_DF.get(str(df_code).strip().upper(), str(df_code))

    def _dt(value):
        if isinstance(value, datetime):
            return value
        text = str(value).strip()
        try:
            return datetime.strptime(text, "%Y-%m-%d %H:%M:%S")
        except ValueError:
            return datetime.strptime(text[:10], "%Y-%m-%d")

    frame = fetch_data_v3(sid, did, df_code, _dt(t_start), _dt(t_end),
                          downsample=downsample, sensor_name=sensor_name)
    if frame is None or frame.empty:
        return {"ok": False, "empty": True}
    field = frame.attrs.get("value_field") or "value"
    seconds = pd.to_datetime(frame["timestamp"], utc=True).astype("int64").to_numpy() / 1e9
    return {str(i): {"Time": float(ts), field: float(v)}
            for i, (ts, v) in enumerate(zip(seconds, frame["value"].to_numpy()))}


# ---------------------------------------------------------------------------
# Prefetch: fill the cache for a whole set of requests up front
# ---------------------------------------------------------------------------
def _unique_coverage(requests_: list[dict]) -> tuple[int, int]:
    """(distinct blocks, of which on disk) across every request -- a block
    two requests share (the same sensor's report window and Δείκτης 2
    reference window overlap by weeks) is counted once, as it is
    downloaded once."""
    seen: set = set()
    cached = 0
    read_allowed = _cache_read_allowed()
    for r in requests_:
        df_code = str(r["df_code"])
        for b0, b1 in block_range(to_unix(r["start"]), to_unix(r["end"])):
            site, name = block_site(r["sid"], r["did"], r.get("sensor_name"), b0, b1)
            key = (site, r["did"], df_code, b0)
            if key in seen:
                continue
            seen.add(key)
            if not read_allowed:
                continue
            path = cache_path(name, site, r["did"], df_code, b0, b1)
            if path is not None and path.exists():
                cached += 1
    return len(seen), cached


def prefetch(requests_: list[dict], log=print, workers: int | None = None) -> dict:
    """Fetch every request in `requests_` so that everything a later stage
    asks for is already a cache hit. Each request is a dict with sid, did,
    df_code, start, end and optionally sensor_name -- the same arguments
    fetch_data_v3 takes. Blocks already on disk are counted, not refetched.

    Returns {"requests", "blocks", "cached", "downloaded", "failed"}.
    Per-request failures are logged and counted; nothing is raised, so a
    sensor the server won't answer for costs the report only its own rows,
    exactly as it would have when its section fetched it itself.
    """
    total_blocks, total_cached = _unique_coverage(requests_)
    to_download = total_blocks - total_cached
    log(f"  [prefetch] {len(requests_)} series, {total_blocks} distinct blocks of {BLOCK_DAYS} days: "
        f"{total_cached} already on disk, {to_download} to download")

    failed = 0
    if to_download:
        # api_rate_limiter's value, read now: Settings can change it at
        # runtime, and the bare name was never imported here -- every
        # prefetch that had something to download died with NameError.
        n_workers = workers or max(1, min(len(requests_),
                                         api_rate_limiter.MAX_CONCURRENT_REQUESTS))
        with ThreadPoolExecutor(max_workers=n_workers, thread_name_prefix="prefetch") as pool:
            futures = {
                pool.submit(fetch_data_v3, r["sid"], r["did"], r["df_code"], r["start"], r["end"],
                            r.get("downsample"), sensor_name=r.get("sensor_name")): r
                for r in requests_
            }
            try:
                for future in as_completed(futures):
                    r = futures[future]
                    try:
                        future.result()
                    except FetchCancelled:
                        raise
                    except Exception as exc:
                        failed += 1
                        log(f"  [prefetch] ! {r.get('sensor_name') or r['sid']} DF={r['df_code']}: {exc}")
            except FetchCancelled:
                pool.shutdown(wait=False, cancel_futures=True)
                log("  [prefetch] cancelled")
                raise

    # Recount: what is on disk now, after the downloads.
    cached_after = _unique_coverage(requests_)[1]
    downloaded = max(0, cached_after - total_cached)
    log(f"  [prefetch] done: {downloaded} block(s) downloaded, "
        f"{total_blocks - cached_after} not cacheable yet (window reaches into today) or failed"
        + (f", {failed} request(s) raised" if failed else ""))
    return {"requests": len(requests_), "blocks": total_blocks, "cached": total_cached,
            "downloaded": downloaded, "failed": failed}
