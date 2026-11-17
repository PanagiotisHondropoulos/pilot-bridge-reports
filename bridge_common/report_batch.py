"""Batch runs that survive an unavailable server -- one module for every
bridge-report project.

SHARED, BYTE-IDENTICAL in Monthly, TQR (bimonthly), Pilot, TER and the
GUI. Edit one copy, copy it to the others; `check_identical_copies()` at
the bottom (and each project's test) says when they have drifted. It is
the first module of the common bridge-report codebase: nothing in it
knows which report it is running.

WHY
    The Greek server answers «Database is temporarily busy» (503) in
    spells lasting minutes to hours. Each generator retries a request a
    number of times and then GIVES UP -- and what happened next differed
    per project: Monthly raised ServerUnavailableError and the batch loop
    stopped the whole run; the Bimonthly and Pilot generators dropped the
    failed block and wrote the report anyway, with a hole in its data and
    nothing on the page to say so; TER did the same inside a window.

WHAT
    run_with_deferral(jobs, run_one) runs every job (one report of one
    bridge, typically). A job that met the server's unavailability --
    either because run_one raised one of `unavailable_errors`, or because
    some fetcher called note_gave_up() while it ran -- is SET ASIDE and
    the next job runs. When the pass is over, the set-aside jobs are
    retried, `retry_rounds` times, each after `cooldown_s`. A retry is
    cheap where the project caches what did arrive (resensys_v3's block
    cache, Monthly's chunk cache): only the missing data is asked for
    again. Any other exception fails that job alone and is not retried.

    After `pause_after` CONSECUTIVE unavailable jobs the run pauses for
    `cooldown_s` before the next one: a server that is simply down would
    otherwise cost the full retry back-off (up to ~17 min) on every
    remaining bridge.

GAVE-UP COUNTER
    note_gave_up() is called by a fetcher at the moment it abandons a
    request after its last attempt on a SERVER error (5xx, timeout,
    dropped connection) -- not on a 4xx, which is a bad request, not an
    unavailable server. gave_up_count() is read before and after a job.
    Thread-safe; process-wide, so a job's fetch worker threads count too.
"""
from __future__ import annotations

import sys
import tempfile
import threading
import time
from pathlib import Path

#: Retry passes over the set-aside jobs, and the wait before each.
DEFER_RETRY_ROUNDS = 2
DEFER_COOLDOWN_S = 10 * 60
#: Consecutive unavailable jobs after which the run pauses for the cool-down.
DEFER_PAUSE_AFTER = 3

_lock = threading.Lock()
_gave_up = 0


def note_gave_up() -> None:
    """A fetcher abandoned a request after its last attempt on a server error."""
    global _gave_up
    with _lock:
        _gave_up += 1


def gave_up_count() -> int:
    with _lock:
        return _gave_up


def download_failures() -> int:
    """Failed downloads so far in this process, for the NO-REPORT-WITH-
    MISSING-DATA rule every generator applies (17/11/2026): a generator
    reads this before and after producing one report and, when the number
    rose, does not save the document -- a report with a hole in its data
    is not a report, and one on disk is taken for finished by the next run.

    The sum of two counters: note_gave_up() above (any fetcher, server
    errors only) and, where the shared v3 fetcher is imported in this
    process, resensys_v3.fetch_failure_count() (every block it could not
    fetch, 4xx included; successful empty answers are not failures). A v3
    give-up is in both, so the number is an upper bound -- what matters is
    whether it changed. Looked up by name on each call so that a generator
    the GUI runs in-process (its own resensys_v3 swapped in under that
    name) counts its own fetches."""
    total = gave_up_count()
    fetcher = sys.modules.get("resensys_v3")
    if fetcher is None:
        try:
            import resensys_v3 as fetcher  # noqa: PLC0415 - optional, per project
        except ImportError:
            fetcher = None
    count = getattr(fetcher, "fetch_failure_count", None)
    if callable(count):
        total += int(count())
    return total


def save_docx_atomically(doc, path) -> None:
    """Save a python-docx Document so that a failed save leaves no partial
    file: written to a temporary file beside `path`, then renamed over it.
    Half a .docx on disk would be skipped as "already generated" by the next
    run (and would not open). Raises what the save raised; an existing
    `path` is untouched then."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, prefix=f".{path.stem}.",
                                         suffix=".docx", delete=False) as stream:
            temporary = Path(stream.name)
            doc.save(stream)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def run_with_deferral(jobs, run_one, *, describe=str, log=print,
                      unavailable_errors: tuple = (),
                      retry_rounds: int | None = None, cooldown_s: float | None = None,
                      pause_after: int | None = None, should_stop=None, sleep=None):
    """Run every job; set aside the ones the server could not serve, retry them later.

    Returns (done, still_unavailable, failed): lists of jobs, `failed` as
    (job, exception) pairs. A job whose last retry still met the server's
    unavailability is in `still_unavailable` -- when it did produce a
    document -- since 17/11/2026 none does: every generator checks
    download_failures() before saving and issues no report with data
    missing -- that document is incomplete and the caller should say so.
    `should_stop()` ends the run early; `sleep(seconds)` is how the
    cool-downs wait (a GUI passes one its Break button interrupts).
    """
    retry_rounds = DEFER_RETRY_ROUNDS if retry_rounds is None else retry_rounds
    cooldown_s = DEFER_COOLDOWN_S if cooldown_s is None else cooldown_s
    pause_after = DEFER_PAUSE_AFTER if pause_after is None else pause_after
    should_stop = should_stop or (lambda: False)
    sleep = sleep or time.sleep

    done: list = []
    failed: list = []
    pending = list(jobs)
    deferred: list = []
    for round_no in range(retry_rounds + 1):
        if round_no > 0:
            if not pending:
                break
            log(f"Retry round {round_no}/{retry_rounds}: {len(pending)} report(s) set aside "
                f"because the server was unavailable; waiting {cooldown_s / 60:.0f} min first.")
            sleep(cooldown_s)
        deferred = []
        consecutive = 0
        for i, job in enumerate(pending):
            if should_stop():
                log("Stopped before every report was produced.")
                return done, deferred + pending[i:], failed
            before = gave_up_count()
            reason = None
            try:
                run_one(job)
                gave_up = gave_up_count() - before
                if gave_up:
                    reason = f"{gave_up} request(s) abandoned after the last retry"
            except unavailable_errors as e:                  # noqa: B030 - a tuple of types
                reason = str(e)
            except Exception as e:                           # noqa: BLE001 - one bad job must not lose the rest
                failed.append((job, e))
                consecutive = 0
                continue
            if reason is None:
                done.append(job)
                consecutive = 0
                continue
            deferred.append(job)
            consecutive += 1
            log(f"! {describe(job)}: server unavailable ({reason}); set aside for a later retry")
            if consecutive >= pause_after and i < len(pending) - 1:
                log(f"! {consecutive} reports in a row found the server unavailable; "
                    f"pausing {cooldown_s / 60:.0f} min before the next one.")
                sleep(cooldown_s)
                consecutive = 0
        pending = deferred
    if deferred:
        log(f"! Still unavailable after {retry_rounds} retry round(s): "
            + ", ".join(describe(j) for j in deferred))
    return done, deferred, failed


def check_identical_copies(root) -> list[str]:
    """The copies of this file under `root` ("75 Software") that differ
    from this one -- empty when all agree. For the projects' tests."""
    from pathlib import Path
    here = Path(__file__).read_bytes()
    others = ["Monthly", "TQR/bimonthly-bridge-reports-main", "Pilot", "TER", "GUI_Smart_Bridges"]
    copies = [Path(root) / p / "bridge_common" / "report_batch.py" for p in others]
    return [str(c.parent.parent.relative_to(root)) for c in copies
            if c.is_file() and c.read_bytes() != here]
