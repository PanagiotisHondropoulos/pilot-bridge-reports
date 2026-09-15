"""ONE estimator of a sensor's dominant frequency f1, shared by the reports.

This file is IDENTICAL in bimonthly-bridge-reports-main and Pilot. Edit it
in one place and copy it to the other; the Bimonthly test suite checks the
two copies still match, the way it does for thermal_compensation.py and
rms_event_detection.py.

WHY ONE ESTIMATOR (review of Μεθοδολογία_Δεικτών_Υγείας, comment 28)
The bimonthly report published f1 from a daily series of 12 s windows on a
first period, but stored -- as the next period's reference -- the median of
the 20 strongest RMS-detected events. Two estimators of the same quantity,
on opposite sides of the ratio f1,m / f1,h: on 21 of 58 accelerometers they
differed by more than 25 %, and by x0.5 or x2 where one of them landed on a
harmonic (KMA-A007-AC-01 12.28 -> 6.06 Hz). The failure threshold of the
old ratio rule, 2.00, was exactly a harmonic jump.

So every f1 that is published, stored, or compared -- in the bimonthly
report, in its history file, and in the pilot report that seeds that
history -- comes from `estimate_f1` below, and from nothing else.

THE RECIPE
  1. events: the RMS-energy detector shared with the GUI
     (rms_event_detection / accel_events), one run per triggered
     recording, each event expanded to its whole recording;
  2. only events of at least MIN_WINDOW_SECONDS are used -- a Hann FFT on a
     shorter window has bins coarser than the modes are apart (comment 28:
     «ελάχιστο μήκος παραθύρου FFT (≥ 10 s)»);
  3. the TOP_EVENTS strongest events by amplitude (max − min), each
     Hann-windowed, FFT-ed, and read in the 1-20 Hz band;
  4. per event, the spectral peak NEAREST THE REFERENCE when a reference
     f1 is given -- so the same mode is tracked and a harmonic cannot be
     mistaken for it -- else the most prominent peak;
  5. f1 = the MEDIAN of those per-event values.

`estimate_f1` returns the value together with how it was obtained, so a
report can print exactly what it stored.
"""
from __future__ import annotations

from dataclasses import dataclass

import numpy as np
import pandas as pd

#: Shortest event (seconds) an FFT is taken on. 10 s gives 0.1 Hz bins.
MIN_WINDOW_SECONDS = 10.0
#: Strongest events, by amplitude, that enter the median.
TOP_EVENTS = 20
#: The band the dominant frequency is read in.
BAND_LOW_HZ = 1.0
BAND_HIGH_HZ = 20.0
#: How far from the reference a candidate peak may sit and still count as
#: "the same mode": within this fraction of the reference frequency.
SAME_MODE_TOLERANCE = 0.25


@dataclass
class F1Estimate:
    f1: float | None
    n_events_detected: int
    n_events_used: int
    per_event: list[float]
    method: str = "median of top-20 RMS events, Hann FFT, ≥10 s windows"
    reference_used: float | None = None

    def as_dict(self) -> dict:
        return {
            "f1": self.f1,
            "n_events_detected": self.n_events_detected,
            "n_events_used": self.n_events_used,
            "method": self.method,
            "reference_used": self.reference_used,
        }


def _sampling_rate(times: pd.Series) -> float | None:
    t = pd.to_datetime(times).sort_values()
    dt = t.diff().dt.total_seconds().dropna()
    dt = dt[(dt > 0) & (dt < 1.0)]
    if dt.empty:
        return None
    return float(1.0 / dt.median())


def spectrum(values: np.ndarray, fs: float) -> tuple[np.ndarray, np.ndarray]:
    """Single-sided amplitude spectrum of a detrended, Hann-windowed record."""
    v = np.asarray(values, dtype=float)
    v = v - np.mean(v)
    n = len(v)
    if n < 8 or fs is None or fs <= 0:
        return np.array([]), np.array([])
    w = np.hanning(n)
    amp = np.abs(np.fft.rfft(v * w)) * 2.0 / np.sum(w)
    freqs = np.fft.rfftfreq(n, d=1.0 / fs)
    return freqs, amp


def dominant_peak(freqs: np.ndarray, amp: np.ndarray, reference: float | None = None
                  ) -> float | None:
    """The dominant frequency in the band -- nearest the reference if given."""
    if freqs.size == 0:
        return None
    band = (freqs >= BAND_LOW_HZ) & (freqs <= BAND_HIGH_HZ)
    if not band.any():
        return None
    f, a = freqs[band], amp[band]
    # local maxima only, so a shoulder of a bigger peak is not "a peak"
    inner = np.zeros_like(a, dtype=bool)
    if a.size >= 3:
        inner[1:-1] = (a[1:-1] > a[:-2]) & (a[1:-1] >= a[2:])
    if not inner.any():
        return float(f[int(np.argmax(a))])
    pf, pa = f[inner], a[inner]
    if reference is not None and reference > 0:
        near = np.abs(pf - reference) <= SAME_MODE_TOLERANCE * reference
        if near.any():
            # the strongest peak among those near the reference
            idx = np.argmax(np.where(near, pa, -np.inf))
            return float(pf[idx])
    return float(pf[int(np.argmax(pa))])


def estimate_f1(events: list[pd.DataFrame], reference: float | None = None,
                time_col: str = "timestamp", value_col: str = "acceleration") -> F1Estimate:
    """f1 from a list of event DataFrames (see the module docstring).

    `events` are the detector's output: each a DataFrame with `time_col`
    and `value_col`. They are ranked by amplitude here; the caller need not
    sort them.
    """
    usable = []
    for ev in events or []:
        if ev is None or len(ev) < 8:
            continue
        t = pd.to_datetime(ev[time_col])
        span = (t.max() - t.min()).total_seconds()
        if span < MIN_WINDOW_SECONDS:
            continue
        usable.append(ev)

    def amplitude(ev: pd.DataFrame) -> float:
        v = pd.to_numeric(ev[value_col], errors="coerce").dropna()
        return float(v.max() - v.min()) if not v.empty else 0.0

    top = sorted(usable, key=amplitude, reverse=True)[:TOP_EVENTS]
    per_event: list[float] = []
    for ev in top:
        fs = _sampling_rate(ev[time_col])
        v = pd.to_numeric(ev[value_col], errors="coerce").dropna().to_numpy()
        freqs, amp = spectrum(v, fs)
        f = dominant_peak(freqs, amp, reference)
        if f is not None:
            per_event.append(f)
    f1 = float(np.median(per_event)) if per_event else None
    return F1Estimate(f1=f1, n_events_detected=len(events or []), n_events_used=len(per_event),
                      per_event=per_event, reference_used=reference)
