"""RMS-energy event detection for HPA acceleration recordings.

This file is IDENTICAL in bimonthly-bridge-reports-main and
pilot-bridge-reports-mf. Edit it in one place and copy it to the other; the
test suite in each project checks the two copies still match.

It is the GUI's "Detect events" (RMS energy) method, so all three tools find
the same events in the same recording. Two things live here:

  * extract_active_segments / _trim_to_neighbors -- ported VERBATIM from
    GUI_Smart_Bridges/accel_core.py. Do not edit them here; if the GUI's
    detector changes, re-port.
  * detect_events -- the complete recipe as the GUI's dialog actually runs it.
    The GUI applies two POST-filters outside accel_core (minimum amplitude,
    maximum duration) that the bare function does not know about; a port of
    the function alone is therefore not the GUI's behaviour. This wrapper is.

PARAMETERS (module constants below). Every value is either the GUI's own or
a deliberate departure from it, and the reason is written next to it.

  DEFAULT_RMS_WINDOW_SECONDS = 0.5
      GUI default. The GUI dialog pre-fills max(0.5, 10*dt), which is 0.5 s
      for the 100 Hz HPA stream (dt = 0.01 s) that is the only input here.
  DEFAULT_NOISE_THRESHOLD_MG = 1.0
      GUI default (accel_core signature). |x| < 1 mg is zeroed before the
      envelope so the noise floor does not inflate it.
  DEFAULT_THRESHOLD_STD_MULT = 1.5
      GUI default (dialog pre-fill "1.5"). Threshold = mean + 1.5 sd of the
      RMS envelope -- adaptive to each recording's own statistics.
  DEFAULT_MIN_AMPLITUDE_MG = 5.0
      GUI dialog pre-fill "5". A candidate whose own peak |a| is under 5 mg is
      dropped. This is the GUI's actual guard against reporting noise blips.
      Measured against the MEAN-REMOVED window, i.e. against the amplitude of
      the movement, not the absolute reading: raw HPA-Z carries ~998 mg of
      gravity, so a comparison against the raw value passes every window ever
      recorded and the guard never fires at all. In the GUI the operator
      removes the mean by hand (Tools > Zero mean) before running the
      detector, which is why this only ever misfired in the batch reports.
  DEFAULT_MAX_DURATION_SECONDS = 60.0
      GUI dialog pre-fill max(60, 20*dt, 1.1*peak span) = 60 s at 100 Hz. A
      candidate spanning longer than this is dropped (slow drift, not an
      event).
  DEFAULT_MIN_DURATION_SECONDS = 0.5
      DEPARTURE. The GUI passes nothing, so accel_core's fallback of 10
      samples (0.1 s at 100 Hz) applies -- and at that floor the detector
      returns its full quota of "events" on pure noise: on synthetic white
      noise of sd 1.0/1.5/2.0/3.0 mg, the 5 mg amplitude filter alone leaves
      0 / 2 / 13 / 21 false events per 2 minutes. A floor of 0.5 s leaves
      0 / 1 / 2 / 2.
      This was 1.0 s, which is longer than a real event: a vehicle passage
      on AMT-DOXA-AC-01 clears the RMS threshold for 0.5-1.0 s, so the 1 s
      floor dropped the whole top of the record -- its nine strongest events
      (53.4, 35.1, 30.5, 24.1, 24.0, 22.4, 22.2, 20.0, 19.1 mg, each lasting
      0.53-0.99 s) were all discarded and the Δείκτης 3 top-20 median came
      out at 11.6 mg instead of 16.1 mg. On that record every floor from the
      10-sample fallback up to 0.5 s finds the same 28 events of >= 5 mg;
      0.75 s already loses 7 of them. 0.5 s is therefore the longest floor
      that costs no real event, and it is the strongest noise rejection
      available at that price. It is also the RMS window width, below which
      a genuine impulse cannot produce a narrower envelope bump anyway.
  DEFAULT_N = 60
      Over-detection cap. The GUI's _trim_to_neighbors doc requires the FULL
      candidate list before capping; callers keep the strongest few (top 5
      charts, top 20 for the Δείκτης 3 FFT median) after this returns.

ADJUSTING THE PARAMETERS. The DEFAULT_* values above are the fallback; the
values actually used live in SETTINGS and can be changed three ways, in
increasing order of precedence:

  1. Environment variables, read once at import (so a launcher such as the
     GUI, which runs this code in-process after setting os.environ, needs no
     code change):
         RMS_N, RMS_WINDOW_SECONDS, RMS_NOISE_THRESHOLD_MG,
         RMS_THRESHOLD_STD_MULT, RMS_MIN_DURATION_SECONDS ("none" = the
         detector's own 10-sample fallback), RMS_MIN_AMPLITUDE_MG
         (0 disables), RMS_MAX_DURATION_SECONDS (0 disables).
  2. configure(**overrides) at run time -- what main.py's --rms-* flags call.
  3. Explicit keyword arguments to detect_events() for one call.

describe() returns the active values in one line; the spectrogram section
prints it once per run so the report log records what was used.

Column contract: a "Time" column (datetime64) and a "Value" column (mg).
Returns slices of df's own rows, strongest peak first.
"""
from __future__ import annotations

import os

import numpy as np
import pandas as pd

DEFAULT_N = 60
DEFAULT_RMS_WINDOW_SECONDS = 0.5
DEFAULT_NOISE_THRESHOLD_MG = 1.0
DEFAULT_THRESHOLD_STD_MULT = 1.5
DEFAULT_MIN_DURATION_SECONDS = 0.5
DEFAULT_MIN_AMPLITUDE_MG = 5.0
DEFAULT_MAX_DURATION_SECONDS = 60.0

# Parameter name -> (environment variable, type). min_duration_seconds may be
# None, meaning "let extract_active_segments use its 10-sample fallback".
_PARAMS = {
    "n": ("RMS_N", int),
    "rms_window_seconds": ("RMS_WINDOW_SECONDS", float),
    "noise_threshold": ("RMS_NOISE_THRESHOLD_MG", float),
    "threshold_std_mult": ("RMS_THRESHOLD_STD_MULT", float),
    "min_duration_seconds": ("RMS_MIN_DURATION_SECONDS", float),
    "min_amplitude": ("RMS_MIN_AMPLITUDE_MG", float),
    "max_duration_seconds": ("RMS_MAX_DURATION_SECONDS", float),
}

SETTINGS: dict = {
    "n": DEFAULT_N,
    "rms_window_seconds": DEFAULT_RMS_WINDOW_SECONDS,
    "noise_threshold": DEFAULT_NOISE_THRESHOLD_MG,
    "threshold_std_mult": DEFAULT_THRESHOLD_STD_MULT,
    "min_duration_seconds": DEFAULT_MIN_DURATION_SECONDS,
    "min_amplitude": DEFAULT_MIN_AMPLITUDE_MG,
    "max_duration_seconds": DEFAULT_MAX_DURATION_SECONDS,
}


def _coerce(name: str, value):
    """Validate one setting. Accepts the string forms the environment and a
    command line produce ("none" for min_duration_seconds)."""
    if name not in _PARAMS:
        raise KeyError(f"unknown RMS parameter {name!r}; known: {', '.join(_PARAMS)}")
    _env, kind = _PARAMS[name]
    if isinstance(value, str):
        value = value.strip()
        if name == "min_duration_seconds" and value.lower() in ("", "none", "null"):
            return None
        value = kind(value)
    if value is None:
        if name == "min_duration_seconds":
            return None
        raise ValueError(f"RMS parameter {name} cannot be None")
    value = kind(value)
    if name == "n" and value < 1:
        raise ValueError("RMS_N must be at least 1")
    if name in ("rms_window_seconds", "noise_threshold", "threshold_std_mult") and value <= 0:
        raise ValueError(f"RMS parameter {name} must be positive")
    if value < 0:
        raise ValueError(f"RMS parameter {name} cannot be negative")
    return value


def configure(**overrides) -> dict:
    """Change the active parameters for the rest of the process.

    Unknown names raise KeyError, invalid values ValueError -- a typo in a
    launcher must not silently run with the defaults. Returns a copy of the
    active settings.
    """
    new = {name: _coerce(name, value) for name, value in overrides.items()}
    SETTINGS.update(new)
    return dict(SETTINGS)


def active_settings() -> dict:
    return dict(SETTINGS)


def describe() -> str:
    """One line with the active values, for the run log."""
    s = SETTINGS
    md = "10 samples" if s["min_duration_seconds"] is None else f"{s['min_duration_seconds']:g} s"
    return (f"[rms-detect] window={s['rms_window_seconds']:g} s, noise<{s['noise_threshold']:g} mg zeroed, "
            f"threshold=mean+{s['threshold_std_mult']:g} sd, min_duration={md}, "
            f"min_amplitude={s['min_amplitude']:g} mg, max_duration={s['max_duration_seconds']:g} s, "
            f"candidates={s['n']}")


def _apply_environment() -> None:
    for name, (env, _kind) in _PARAMS.items():
        raw = os.environ.get(env)
        if raw is not None and raw.strip() != "":
            SETTINGS[name] = _coerce(name, raw)


_apply_environment()


# ---------------------------------------------------------------------------
# Ported VERBATIM from GUI_Smart_Bridges/accel_core.py -- do not edit here
# ---------------------------------------------------------------------------

def _trim_to_neighbors(windows: list) -> list:
    """Clip each window (a list of DataFrames, each with a "Time" column)
    to the midpoint toward its nearest neighbour's own peak, matched by
    TIME ORDER (not strength) -- so a window never shows so much as a
    slice of whichever event comes right before or after it. Preserves
    the input list's own order/positions (only trims each entry's rows,
    doesn't reorder or drop any).

    IMPORTANT: call this on the FULL candidate set, before capping to
    however many you actually want to keep -- trimming only an
    already-truncated top-N can miss a weaker nearby candidate that fell
    just outside the cut, leaving its data sitting uncredited inside a
    stronger neighbour's window. Both callers below over-detect (more
    candidates than the caller asked for) or use their own full
    pre-truncation list for exactly this reason, and slice down to n
    only AFTER this runs.
    """
    if len(windows) < 2:
        return windows
    tagged = [(w.loc[w["Value"].abs().idxmax(), "Time"], w) for w in windows]
    order = sorted(range(len(tagged)), key=lambda i: tagged[i][0])

    trimmed = [None] * len(tagged)
    for rank, i in enumerate(order):
        peak_t, w = tagged[i]
        mask = pd.Series(True, index=w.index)
        if rank > 0:
            prev_peak_t = tagged[order[rank - 1]][0]
            mask &= w["Time"] >= peak_t - (peak_t - prev_peak_t) / 2
        if rank < len(order) - 1:
            next_peak_t = tagged[order[rank + 1]][0]
            mask &= w["Time"] <= peak_t + (next_peak_t - peak_t) / 2
        trimmed[i] = w[mask].copy()
    return trimmed


def extract_active_segments(df: pd.DataFrame, n: int = 5, rms_window_seconds: float = 0.5,
                            min_duration_seconds: float | None = None, noise_threshold: float = 1.0,
                            threshold_std_mult: float = 1.5) -> list:
    """RMS-energy-threshold event detection -- ported from a MATLAB/Python
    reference (test.m / extract_active_segments.m, and its extract_active_
    segments.py translation) developed alongside this project for the same
    HPA acceleration data.

    An alternative to top_peak_windows above, not a replacement for it:
    that one always returns exactly n fixed-width windows around the n
    single largest samples, with no amplitude threshold at all -- it can't
    tell a genuine shock from ordinary noise, and "finds" n events even in
    a perfectly quiet recording, because nothing is actually being
    compared against anything. This one instead:

      1. Zero-means the signal and clips samples under noise_threshold
         (in the same units as df["Value"], mg here) to zero, so they
         don't inflate the RMS envelope.
      2. Computes a sliding-window RMS envelope (rms_window_seconds,
         convolution-based, matching check_rms_values.m).
      3. Derives an ADAPTIVE threshold from the envelope's own statistics
         -- mean + threshold_std_mult standard deviations (1.5 by
         default) -- rather than a fixed number, so it adapts to how
         noisy or quiet this particular recording is.
      4. Finds the CONTIGUOUS regions where the envelope stays at or above
         that threshold, so segment length reflects how long the real
         elevated-energy episode actually lasted (a long shaking episode
         stays one segment; a single spike is a short one) instead of
         top_peak_windows' one-size-fits-all crop.
      5. Drops any segment shorter than min_duration_seconds -- default
         None means 10 sample periods (10*dt), not a fixed number of
         seconds, so it scales with this signal's own sampling rate the
         same way rms_window_seconds and threshold_std_mult already
         adapt to its own amplitude statistics.
      6. Trims every surviving segment (not just the top n -- see
         _trim_to_neighbors) toward the midpoint to its nearest
         neighbour -- the RMS envelope smears each event's footprint by
         roughly rms_window_seconds in each direction, so two events
         close together in time can otherwise end up with segments that
         bleed into each other.

    Returns up to n segment DataFrames (df's own rows, unmodified Value
    column -- the same raw-window contract top_peak_windows has), sorted
    strongest-first by peak |Value| within each segment, so this is a
    drop-in alternative wherever top_peak_windows is used. Can legitimately
    return fewer than n, or none at all, for a recording with no segment
    that clears the threshold -- unlike top_peak_windows, which always
    returns n as long as there's any data left.
    """
    df = df.reset_index(drop=True)
    values = pd.to_numeric(df["Value"], errors="coerce").to_numpy(dtype=float)
    if len(values) == 0:
        return []

    dt = df["Time"].diff().dt.total_seconds().median()
    if not dt or dt <= 0 or np.isnan(dt):
        return []
    if min_duration_seconds is None:
        min_duration_seconds = 10 * dt

    zero_meaned = values - np.nanmean(values)
    filtered = np.where(np.abs(zero_meaned) < noise_threshold, 0.0, zero_meaned)
    filtered = np.nan_to_num(filtered)

    win_samples = max(int(round(rms_window_seconds / dt)), 1)
    kernel = np.ones(win_samples) / win_samples
    rms_env = np.sqrt(np.convolve(filtered ** 2, kernel, mode="same"))

    threshold = np.nanmean(rms_env) + threshold_std_mult * np.nanstd(rms_env)
    active = (rms_env >= threshold).astype(int)

    edges = np.diff(np.concatenate(([0], active, [0])))
    starts = np.where(edges == 1)[0]
    ends = np.where(edges == -1)[0] - 1

    min_samples = max(int(np.ceil(min_duration_seconds / dt)), 1)
    segments = []
    for start, end in zip(starts, ends):
        if end - start + 1 < min_samples:
            continue
        segments.append(df.iloc[start:end + 1].copy())

    segments.sort(
        key=lambda seg: pd.to_numeric(seg["Value"], errors="coerce").abs().max(),
        reverse=True)
    # Trim the FULL segment list (every one that cleared the RMS
    # threshold and min_duration, not just the top n) before slicing --
    # see _trim_to_neighbors' own docstring for why that order matters.
    return _trim_to_neighbors(segments)[:n]


# ---------------------------------------------------------------------------
# The complete recipe, as the GUI's Detect-events dialog runs it
# ---------------------------------------------------------------------------

_UNSET = object()


def detect_events(df: pd.DataFrame, n=_UNSET, rms_window_seconds=_UNSET, noise_threshold=_UNSET,
                  threshold_std_mult=_UNSET, min_duration_seconds=_UNSET, min_amplitude=_UNSET,
                  max_duration_seconds=_UNSET) -> list:
    """extract_active_segments followed by the GUI's two post-filters.

    Any parameter not given explicitly comes from SETTINGS (defaults, then
    environment, then configure()) -- see the module docstring.

    Mirrors GUI_Smart_Bridges/main.py::_detect_events_current: candidates
    whose own peak |Value| is below min_amplitude are dropped (a noise-level
    blip that cleared the adaptive threshold is not an event), then
    candidates whose window spans more than max_duration_seconds are dropped
    (a slowly-decaying segment is not a discrete event). Either filter is
    disabled by passing 0. Order is preserved: strongest peak first.

    The min_amplitude comparison is made against the peak of the MEAN-REMOVED
    window, using df's own mean -- the same zero-meaning extract_active_
    segments does before building the envelope. Raw HPA-Z sits at ~998 mg of
    gravity, so comparing the raw value against a 5 mg floor passes every
    window unconditionally and silently disables the only guard against
    reporting noise as an event.

    Returns [] when nothing survives -- callers decide what to show instead
    (the fixed-width peak windows, typically) and should say so in the
    report, because "no event" is a finding, not a failure.
    """
    if df is None or df.empty:
        return []
    given = {"n": n, "rms_window_seconds": rms_window_seconds, "noise_threshold": noise_threshold,
             "threshold_std_mult": threshold_std_mult, "min_duration_seconds": min_duration_seconds,
             "min_amplitude": min_amplitude, "max_duration_seconds": max_duration_seconds}
    p = {name: (SETTINGS[name] if value is _UNSET else value) for name, value in given.items()}
    n, min_amplitude, max_duration_seconds = p["n"], p["min_amplitude"], p["max_duration_seconds"]
    windows = extract_active_segments(
        df, n=n, rms_window_seconds=p["rms_window_seconds"],
        min_duration_seconds=p["min_duration_seconds"],
        noise_threshold=p["noise_threshold"], threshold_std_mult=p["threshold_std_mult"])
    if min_amplitude > 0:
        mean = np.nanmean(pd.to_numeric(df["Value"], errors="coerce").to_numpy(dtype=float))
        windows = [w for w in windows
                   if (pd.to_numeric(w["Value"], errors="coerce") - mean).abs().max()
                   >= min_amplitude]
    if max_duration_seconds > 0:
        windows = [w for w in windows
                   if (w["Time"].max() - w["Time"].min()).total_seconds() <= max_duration_seconds]
    return windows
