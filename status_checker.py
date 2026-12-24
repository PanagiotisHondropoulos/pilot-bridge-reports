"""
status_checker.py
=================
The one implementation behind battery/charge/hpa/signal/strain/wls
_checker.py.

Those six modules were ~95% identical copies of each other (~530 lines
that differed only in an endpoint name, a log label, the Greek sentence
they produce and which key the reading is filed under in `metrics`).
They are now thin wrappers around check_status() below, so a fix to the
request handling -- a timeout, a retry, an auth guard -- lands in all six
at once instead of needing six edits.

Their public API is unchanged: each module still exports
check_<name>(did) and still returns the same dict shape
({ok, raw, latest_time, explain, metrics}, or {ok: False, error/...} on
failure), so main.py's imports and call sites are untouched.

THREE VERDICTS (08/12/2026, from Globiled's status_client.py of 03/11).
The server answers good, bad, or neither: for a device with no recent
reading it says {"status": "no_data", "reason": "No battery reading in the
last 24 hours"} (checked on the Greek staging server, 08/12/2026). This
module used to count everything that was not a pass word as BAD, so such a
device was printed as «ΑΔΥΝΑΜΗ» -- and since 04/11 (1c2d00b) shown as a bad
reading rather than N/A. Now the result carries "verdict": True, False or
None, and "reason" (in Greek) when the server gave no verdict. A 200 reply
that is not an object or carries "error" is a failed check, not a verdict.
The requests go through the shared api_rate_limiter, and 429/5xx answers
are retried like a dropped connection.
"""
from __future__ import annotations

import os as _bc_os
import sys as _bc_sys
_BC_DIR = _bc_os.path.normpath(_bc_os.path.join(_bc_os.path.dirname(_bc_os.path.abspath(__file__)), "bridge_common"))
if _BC_DIR not in _bc_sys.path:  # shared modules: see bridge_common/README.md
    _bc_sys.path.insert(0, _BC_DIR)
import os
from pathlib import Path

import time

import requests
import urllib3
from dotenv import load_dotenv

import random
import re
import unicodedata
from types import SimpleNamespace

from resensys_hosts import API_KEY, API_KEY_HEADER, API_ROOT
from utils import round_value
try:  # the shared batch module (report_batch.py); optional so this file runs on its own
    from report_batch import note_gave_up
except ImportError:  # pragma: no cover
    def note_gave_up() -> None:
        pass
try:  # the shared request pacing (api_rate_limiter.py), as every data fetch uses
    from api_rate_limiter import acquire_slot, release_slot, wait_for_gap, retry_after_seconds
except ImportError:  # pragma: no cover
    def acquire_slot() -> None:
        pass

    def release_slot() -> None:
        pass

    def wait_for_gap() -> None:
        pass

    def retry_after_seconds(exc):
        return None

# pilot-bridge-reports talks to the v3 API with verification off; keep that
# posture here rather than silently tightening it during the merge.
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# Load API key from secrets/.env (explicit path, not cwd-dependent).
secrets_dir = Path(__file__).parent / "secrets"
load_dotenv(secrets_dir / ".env")

REQUEST_TIMEOUT = 60
# The same kind of ladder as the data downloads (sensor_data): 5 attempts,
# 1-2-4-8 s with jitter, so a few seconds of "Database temporarily busy"
# are waited out instead of withholding the report. A Retry-After from the
# server is honoured up to MAX_RETRY_AFTER_SECONDS.
MAX_ATTEMPTS = 5
RETRY_SLEEP_SECONDS = 1
MAX_RETRY_AFTER_SECONDS = 300

# Status words that mean "healthy". Each checker adds its own Greek
# variants on top; these are deliberately kept per-checker rather than
# unified, because widening the set for a given quantity would flip real
# report verdicts from FAIL to PASS.
BASE_PASS_WORDS = ("ok", "pass", "good", "within")

#: Status words of a BAD verdict (matched at the start of a word, accents and
#: case ignored, so "below"/"flow" are not "low" and «ΕΚΤΟΣ» is «εκτός»).
#: A status that is neither a pass word nor one of these is no verdict (None)
#: and the report shows the server's own word.
BAD_WORDS = ("bad", "fail", "low", "weak", "critical", "alarm", "outside", "out of",
             "exceed", "abnormal", "anomal", "fault", "offline", "disconnect",
             "warn", "poor", "degraded", "stale", "noisy", "saturat", "broken",
             "κακ", "αδύναμ", "εκτός")
#: Statuses that say there is nothing to judge. Checked before the pass
#: words, so that no substring of them can ever read as healthy.
NO_VERDICT_STATUSES = ("no_data", "no data", "nodata", "unknown", "unavailable",
                       "not_configured", "not configured", "n/a", "none", "",
                       # A device the server cannot type (code_name "Unknown"):
                       # 4 rows in the Epirus run of 08/12/2026.
                       "undefined", "null", "nan")
#: Answers retried like a dropped connection (the server is busy or down).
RETRY_STATUS = (429, 500, 502, 503, 504)

#: The server's reasons for giving no verdict, in Greek for the report
#: (Globiled's status_client.py, 03/11/2026).
REASONS_EL = {
    "no battery reading in the last 24 hours":
        "Δεν υπάρχουν μετρήσεις μπαταρίας τις τελευταίες 24 ώρες",
    "no recent acceleration reading":
        "Δεν υπάρχουν πρόσφατες μετρήσεις επιτάχυνσης",
    "acceleration configuration threshold is unavailable":
        "Δεν είναι διαθέσιμη η ρύθμιση ορίου επιτάχυνσης",
    "historical hpa classifier is not configured":
        "Δεν είναι διαθέσιμο το μοντέλο αξιολόγησης επιτάχυνσης",
}
NO_VERDICT_DEFAULT = "Ο διακομιστής δεν έδωσε αξιολόγηση"


def reason_text(reason) -> str:
    """The server's reason for no verdict, in Greek. An English reason this
    table does not know is not copied into a Greek report: a "no ...
    reading" becomes «Δεν υπάρχουν πρόσφατες μετρήσεις», anything else the
    general sentence (the original goes to the log)."""
    text = str(reason or "").strip()
    if not text:
        return NO_VERDICT_DEFAULT
    known = REASONS_EL.get(text.lower().rstrip("."))
    if known:
        return known
    if re.search(r"[Α-Ωα-ωά-ώ]", text):
        return text  # already Greek
    if re.match(r"(?i)no\b.*\breading", text):
        return "Δεν υπάρχουν πρόσφατες μετρήσεις"
    return NO_VERDICT_DEFAULT


def _plain(text: str) -> str:
    """Lower case, accents removed («ΑΔΎΝΑΜΗ» -> «αδυναμη»)."""
    decomposed = unicodedata.normalize("NFD", str(text).strip().lower())
    return "".join(c for c in decomposed if unicodedata.category(c) != "Mn")


def _has_word(text: str, words) -> bool:
    """Any of `words` at the start of a word of `text` (both _plain)."""
    return any(re.search(rf"(?<![^\W_]){re.escape(_plain(w))}", text) for w in words)


def verdict_of(upstream: dict, pass_words: tuple[str, ...]) -> bool | None:
    """True (healthy), False (bad) or None (the server gave no verdict)."""
    if isinstance(upstream.get("ok"), bool):
        return upstream["ok"]
    status = upstream.get("status", "")
    if not isinstance(status, str):
        return None
    s = _plain(status)
    if s in NO_VERDICT_STATUSES or re.match(r"no\b.*\b(reading|data|measurement)", s):
        return None
    if re.search(r"\bnot\b", s) and _has_word(s, pass_words):
        return False  # "not ok", "not good"
    if _has_word(s, BAD_WORDS):
        return False
    if _has_word(s, pass_words):
        return True
    return None


def unrecognised_status(upstream: dict) -> str | None:
    """The server's status word when it is neither a verdict this module
    knows nor a "nothing to judge" status, else None. The report then shows
    that word instead of claiming the server gave no verdict."""
    status = upstream.get("status")
    if not isinstance(status, str):
        return None
    s = _plain(status)
    if s in NO_VERDICT_STATUSES or re.match(r"no\b.*\b(reading|data|measurement)", s):
        return None
    return status.strip()


def check_status(did: str, *, endpoint: str, log_label: str,
                 explain_good: str, explain_bad: str,
                 metrics: tuple[tuple[str, str], ...],
                 pass_words: tuple[str, ...] = BASE_PASS_WORDS,
                 extra_logged_fields: tuple[str, ...] = ()) -> dict:
    """POST {API_ROOT}/{endpoint} with {"did": did} and interpret the reply.

    Parameters
    ----------
    endpoint : str
        Path under the v3 API root, e.g. "battery_status".
    log_label : str
        Human name used in the progress prints ("Battery", "RSSI", ...).
    explain_good, explain_bad : str
        Greek sentences for the report, formatted with {latest}.
    metrics : tuple of (metric_name, upstream_field) pairs
        Which upstream fields land in the returned "metrics" dict and
        under what name, e.g. (("Battery Voltage", "latest"),).
    pass_words : tuple of str
        Lowercased substrings of `status` that count as healthy.
    extra_logged_fields : tuple of str
        Additional upstream keys to echo in the progress print.

    The healthy/unhealthy sentence is chosen from the SAME verdict that
    sets "ok", rather than from its own separate equality test. Before,
    `passed` used a broad substring match while the sentence used a
    strict `status == "good"`, so an upstream status of "OK" or "within
    range" produced ok=True alongside a sentence stating the sensor was
    faulty -- a contradiction that went straight into the client report.
    """
    if not did:
        return {"ok": False, "error": "did required"}
    # Without this the header goes out as X-API-Key: None (secrets/.env
    # missing or unreadable) and the failure surfaces as a confusing
    # upstream error rather than the real cause.
    if not API_KEY:
        return {"ok": False, "error": "API_KEY not set (create secrets/.env)"}

    # Retry with backoff, as each per-checker copy did before the six were
    # merged into this module. The timeout is the addition: without one a
    # single unresponsive request hangs the whole report indefinitely.
    # A 429/5xx answer is retried too (waiting out Retry-After when the
    # server sends one); the last failure counts as a give-up, so a batch
    # run sets the bridge aside and redoes it later.
    r = None
    error = None
    sleep_for = RETRY_SLEEP_SECONDS
    for attempt in range(MAX_ATTEMPTS):
        r, error = None, None
        acquire_slot()
        try:
            wait_for_gap()
            print(f"Checking {log_label} for DID: {did}")
            r = requests.post(
                f"{API_ROOT}/{endpoint}",
                headers={
                    API_KEY_HEADER: API_KEY,
                    "Content-Type": "application/json"
                },
                json={"did": did},
                timeout=REQUEST_TIMEOUT,
                verify=False,
            )
        except requests.RequestException as e:
            error = e
        finally:
            release_slot()
        if r is not None and r.status_code not in RETRY_STATUS:
            break
        what = error if r is None else f"HTTP {r.status_code}"
        if attempt < MAX_ATTEMPTS - 1:
            wait = retry_after_seconds(SimpleNamespace(response=r)) if r is not None else None
            delay = sleep_for * random.uniform(0.5, 1.5)
            if wait is not None:
                delay = min(max(delay, wait), MAX_RETRY_AFTER_SECONDS)
            print(f"{log_label} check retry {attempt + 1}/{MAX_ATTEMPTS}: {what}")
            time.sleep(delay)
            sleep_for *= 2
        else:
            print(f"Error checking {log_label}: {what}")
            note_gave_up()  # a batch run sets the bridge aside and redoes it later
            if r is None:
                return {"ok": False, "error": f"upstream error: {error}"}

    if r.status_code != 200:
        if r.status_code == 403 and "/staging/" in API_ROOT and "route is disabled" in r.text.lower():
            return {"ok": False, "status_code": 403, "fetch_ok": False,
                    "error": "Status route is unavailable in staging"}
        return {"ok": False, "status_code": r.status_code, "body": r.text}

    try:
        upstream = r.json()
    except ValueError:
        upstream = None
    # A 200 that is not an answer: a failed check, not a verdict.
    if not isinstance(upstream, dict) or upstream.get("error"):
        detail = upstream.get("error") if isinstance(upstream, dict) else type(upstream).__name__
        print(f"{log_label} check: invalid response ({detail})")
        return {"ok": False, "error": f"invalid response: {detail}"}

    print(f"{log_label} backend response: {upstream}")
    print(f"  - status: {upstream.get('status')}")
    print(f"  - latest: {upstream.get('latest')}")
    for field in extra_logged_fields:
        print(f"  - {field}: {upstream.get(field)}")
    print(f"  - latest_time: {upstream.get('latest_time')}")

    latest = upstream.get("latest", "")
    latest_time = upstream.get("latest_time", "")

    # Verdict first, sentence second -- see the docstring.
    verdict = verdict_of(upstream, pass_words)
    result = {
        "ok": verdict is True,
        "verdict": verdict,
        "raw": upstream,
        "latest_time": latest_time,
        "metrics": {name: round_value(upstream.get(field, ""))
                    for name, field in metrics},
    }
    if verdict is None:
        if upstream.get("reason"):
            print(f"  - reason: {upstream.get('reason')}")
        word = unrecognised_status(upstream)
        if word and not upstream.get("reason"):
            print(f"  ! status not recognised: {word!r}")
            result["reason"] = result["explain"] = f"Απάντηση του διακομιστή: «{word}»"
        else:
            result["reason"] = result["explain"] = reason_text(upstream.get("reason"))
    else:
        result["explain"] = (explain_good if verdict else explain_bad).format(latest=latest)
    return result
