# -*- coding: utf-8 -*-
"""
Shared rate limiter for Resensys API requests.

SHARED: edited in 75 Software/bridge_common and copied into Pilot, Bimonthly,
TER and the GUI by bridge_common/sync_common.py. Do not edit a project copy.

Call `acquire_slot()` / `wait_for_gap()` immediately before every
requests.post(), and `release_slot()` in a finally block. Two independent
limits apply:

  * an aggregate REQUEST RATE  -- at most one request start per
    MIN_REQUEST_INTERVAL seconds (env: API_MIN_REQUEST_INTERVAL)
  * a CONCURRENCY cap          -- at most N requests in flight at once
    (env: MAX_API_WORKERS)

Report generation is network-bound, so these two numbers set the wall-clock
cost of a run more than anything else here. Throughput is

    min(1 / MIN_REQUEST_INTERVAL, MAX_API_WORKERS / server_seconds)

so raising one alone is usually wasted: whichever term is not raised simply
becomes the binding one. Both defaults were raised together, on the project
owner's explicit instruction, accepting roughly double the load on Resensys.
Set the environment variables to go back to the gentler pair:

    MAX_API_WORKERS=3 API_MIN_REQUEST_INTERVAL=1.0

A project that needs other defaults sets these variables with
os.environ.setdefault() BEFORE its first import of this module: TER does, to
keep its unattended runs at one request at a time, 2 s apart. `configure()`
changes the two limits at run time (the GUI's Settings > Pacing), and
`describe()` prints the active settings and the throughput they imply.

For parallel batch execution across processes, divide the budget: each process
should get MAX_API_WORKERS=1 so the machine as a whole stays within the cap.
The run_*.py batch scripts already do this and are unaffected by the new
defaults.

CIRCUIT BREAKER
After API_FAILURE_THRESHOLD consecutive server failures the circuit opens and
every further request waits out an API_COOLDOWN_SECONDS cooldown before it is
allowed to start. `note_server_failure()` counts a failure, `note_success()`
clears the count, and `wait_for_gap()` is what actually holds requests back
while the circuit is open. The point is to stop hammering a server that is
already down -- the Greek host is the only one we may talk to, so a run must
back off from it rather than move elsewhere.
"""
from __future__ import annotations

import os
import threading
import time
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime

# 8 in flight, no gap (18/11/2026): what Globiled asked for once the staging
# server queues requests and answers a full queue with Retry-After (13/11/2026),
# and what the GUI's Settings > Pacing > Fast now is. Measured on real
# downloads: three times faster than the previous 4 / 0.75 s, no failures.
MAX_CONCURRENT_REQUESTS = int(os.getenv("MAX_API_WORKERS", "8"))
MIN_REQUEST_INTERVAL = float(os.getenv("API_MIN_REQUEST_INTERVAL", "0.0"))
API_FAILURE_THRESHOLD = int(os.getenv("API_FAILURE_THRESHOLD", "5"))
API_COOLDOWN_SECONDS = float(os.getenv("API_COOLDOWN_SECONDS", "60"))

# Kept as private aliases: existing callers imported these names.
_MAX_CONCURRENT_REQUESTS = MAX_CONCURRENT_REQUESTS
_MIN_REQUEST_INTERVAL = MIN_REQUEST_INTERVAL

_request_semaphore = threading.Semaphore(MAX_CONCURRENT_REQUESTS)
_next_slot_time: float = 0.0
_schedule_lock = threading.Lock()

_consecutive_failures = 0
_circuit_open_until: float = 0.0
_circuit_lock = threading.Lock()

#: Longest single sleep while waiting out an open circuit. Bounded so the
#: wait re-reads the remaining time instead of oversleeping a short cooldown.
_CIRCUIT_POLL_SECONDS = 1.0

# Ceiling for callers' exponential retry backoff. Without a cap, a
# doubling ladder over 10 attempts reaches a 512 s sleep and spends ~34
# min per device/axis before giving up -- so a whole-region run against a
# down server looks hung for hours rather than failing in reasonable
# time. Capped, the same 10 attempts span roughly 2-3 minutes while still
# backing off properly.
MAX_BACKOFF_SECONDS = 30


def configure(min_interval: float | None = None, max_workers: int | None = None) -> None:
    """Change the two pacing limits at run time -- the GUI's Settings >
    Pacing does this; a generator gets the same values through the
    environment variables above, which its own import reads.

    The concurrency semaphore is replaced, so call this while no request is
    in flight (the GUI only calls it from Settings, between runs); a slot
    acquired on the old semaphore would otherwise be released on the new one.
    """
    global MIN_REQUEST_INTERVAL, MAX_CONCURRENT_REQUESTS, _request_semaphore
    global _MIN_REQUEST_INTERVAL, _MAX_CONCURRENT_REQUESTS
    if min_interval is not None:
        MIN_REQUEST_INTERVAL = _MIN_REQUEST_INTERVAL = max(0.0, float(min_interval))
    if max_workers is not None:
        MAX_CONCURRENT_REQUESTS = _MAX_CONCURRENT_REQUESTS = max(1, int(max_workers))
        _request_semaphore = threading.Semaphore(MAX_CONCURRENT_REQUESTS)


def acquire_slot() -> None:
    """Block until a concurrency slot is free."""
    _request_semaphore.acquire()


def release_slot() -> None:
    """Release the concurrency slot after the call completes (or fails)."""
    _request_semaphore.release()


def note_server_failure() -> None:
    """Count one server failure; open the circuit at API_FAILURE_THRESHOLD.

    A circuit that is already open is left with the cooldown it has, so a
    burst of failures cannot keep pushing the reopening time away.
    """
    global _consecutive_failures, _circuit_open_until
    with _circuit_lock:
        _consecutive_failures += 1
        if _consecutive_failures >= API_FAILURE_THRESHOLD:
            now = time.monotonic()
            if _circuit_open_until <= now:
                _circuit_open_until = now + API_COOLDOWN_SECONDS


def note_success() -> None:
    """Clear the consecutive-failure count after a request that succeeded."""
    global _consecutive_failures
    with _circuit_lock:
        _consecutive_failures = 0


def _circuit_remaining() -> float:
    """Seconds left on an open circuit; <= 0 when it is closed."""
    with _circuit_lock:
        return _circuit_open_until - time.monotonic()


def retry_after_seconds(exc) -> float | None:
    """Seconds the server asked us to wait, from a Retry-After header.

    Both header forms are accepted -- a number of seconds and an HTTP-date.
    Returns None when there is no response, no header, an unparseable one, or
    a date already in the past, so the caller keeps its own backoff. A
    positive delay is floored at 1 s. It lives here, beside the breaker,
    because every fetch path in the project needs the same reading of it.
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


def is_client_error(exc) -> bool:
    """True for an HTTP 4xx, which is about the REQUEST, not the server.

    A 4xx must not count towards the breaker: retrying it elsewhere or later
    would only repeat the same bad request.
    """
    status = getattr(getattr(exc, "response", None), "status_code", None)
    return status is not None and 400 <= status < 500


def wait_for_gap() -> None:
    """Block until this request is allowed to start.

    Waits out an open circuit first (see CIRCUIT BREAKER in the module
    docstring), then the aggregate request-rate gap below.

    Reserves the next start time under a short lock and sleeps OUTSIDE it.
    The previous version slept while holding the lock, which serialised every
    request against every other: with a 1.0 s interval no two requests could
    overlap at all, so the concurrency cap above it was almost inert and
    adding workers changed nothing. Threads now queue for distinct start
    times and their sleeps run in parallel, so concurrency does what it says
    while the aggregate rate stays exactly as configured.
    """
    global _next_slot_time
    while True:
        remaining = _circuit_remaining()
        if remaining <= 0:
            break
        time.sleep(min(remaining, _CIRCUIT_POLL_SECONDS))
    with _schedule_lock:
        now = time.monotonic()
        start_at = max(now, _next_slot_time)
        _next_slot_time = start_at + MIN_REQUEST_INTERVAL
    delay = start_at - time.monotonic()
    if delay > 0:
        time.sleep(delay)


def describe() -> str:
    """One-line summary of the active limits and the throughput they imply."""
    rate = 1.0 / MIN_REQUEST_INTERVAL if MIN_REQUEST_INTERVAL > 0 else float("inf")
    return (
        f"[rate-limit] max_concurrent={MAX_CONCURRENT_REQUESTS} "
        f"min_interval={MIN_REQUEST_INTERVAL}s -> ceiling {rate:.2f} req/s "
        f"({rate * 60:.0f} req/min), whichever is lower against "
        f"concurrency/server_time; breaker: open after {API_FAILURE_THRESHOLD} "
        f"consecutive failures, cooldown {API_COOLDOWN_SECONDS}s"
    )


if __name__ == "__main__":
    print(describe())
