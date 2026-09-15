"""Thermal (temperature) compensation of strain -- the GUI's method.

This file is IDENTICAL in bimonthly-bridge-reports-main and
pilot-bridge-reports-mf. Edit it in one place and copy it to the other; the
Bimonthly test suite checks the two copies still match.

Everything below the constants is ported VERBATIM from
GUI_Smart_Bridges/strain_core.py (thermal_compensate and its two helpers),
so the reports and the GUI produce the same corrected strain from the same
data. Do not edit the ported functions here; if the GUI changes, re-port.

WHAT CHANGED against the method both report projects used before
(quiet-window ordinary least squares, "_fit_and_compensate_baseline"):

  1. Regression: trimmed Theil-Sen (median of pairwise slopes, then the
     worst 10% of points by residual dropped and the line re-fit) instead of
     np.polyfit on the quietest 20% of 2-hour windows. Robust to outliers and
     live-load events by construction rather than by trying to find quiet
     hours first.
  2. Reference: the correction is  strain - slope * (T - mean(T)).
     The old code subtracted the WHOLE fitted line (slope*T + intercept), so
     the "corrected" strain was the residual around zero and lost its level.
     Now the corrected strain stays on the strain's own scale: at the mean
     temperature of the window the correction is exactly zero. This matters
     for Δείκτης 1, whose daily |mean| + std is compared with εεπ -- the
     level is the quantity being judged, so it must survive the correction.
  3. No T0. There is no reference-temperature input; the window mean is the
     reference. e0 (initial strain) is still subtracted by the caller BEFORE
     calling thermal_compensate, exactly as the GUI's Calibrate step does.
  4. No 5-point median pre-filter of the strain.

Inputs to thermal_compensate are three equal-length, already-aligned arrays;
the caller does the nearest-within-tolerance join (2 h in the GUI, the
Bimonthly reports and the pilot reports alike).

PARAMETERS (defined with the ported code below, GUI values)
  _THEILSEN_MAX_POINTS = 4000   subsample cap for the O(n²)-memory fit
  _TRIM_FRACTION       = 0.10   worst-residual share excluded from the re-fit
"""
from __future__ import annotations

import numpy as np
import pandas as pd
from scipy.stats import theilslopes


# ---------------------------------------------------------------------------
# Ported VERBATIM from GUI_Smart_Bridges/strain_core.py -- do not edit here
# ---------------------------------------------------------------------------

# Above this many samples, the Theil-Sen fit is computed on a random
# subsample rather than every point. theilslopes() is O(n^2) in MEMORY,
# not just time -- it materialises every pairwise slope -- so it does not
# degrade gracefully: ~300 points costs a few MB, 10,000 costs ~2.5 GB,
# and 20,000 is enough for the OS to SIGKILL the whole process ("zsh:
# killed", no traceback). That was never hit while compensation only ran
# on hourly-resampled series (a few hundred points), but correcting the
# series actually on screen means a native-rate record reaches it
# directly.
#
# 2000 keeps the worst case around 2M pairs / ~130 MB, while still being
# far more points than a slope estimate needs -- Theil-Sen's whole appeal
# is that its median-of-slopes estimate is stable and outlier-resistant,
# so a random subsample of a couple of thousand lands essentially on the
# same line as the full set.
#
# Lowered from 4000 for speed: the cost is quadratic, so halving the cap
# quarters the fit. Measured on real CRE-GIOF strain/temperature pairs,
# 0.50 s -> 0.13 s per fit, and a bimonthly report runs 48 of them (12
# sensors x 2 windows x the trimmed fit's own 2 passes) -- the single
# largest block of time in a fully-cached run. The price, on those same
# sensors, is a fitted slope that moves by 0.6-2.8%; applied to a thermal
# correction of a few tens of με that is sub-με on the corrected series.
# 1500 and 1000 saved little further absolute time and roughly doubled
# that error, so 2000 is the knee.
_THEILSEN_MAX_POINTS = 2000


def _theilslopes_capped(y, x, max_points: int = _THEILSEN_MAX_POINTS):
    """theilslopes(y, x) -> (slope, intercept), subsampling first when
    there are more than max_points samples. See _THEILSEN_MAX_POINTS on
    why the cap exists at all.

    The subsample is only used to FIT the line; callers apply the
    resulting slope to every original point, so no data is dropped from
    the corrected output -- only from the regression that determines how
    steep the correction is. Seeded so the same input always produces
    the same fit rather than a slightly different slope on each click.
    """
    y = np.asarray(y, dtype=float)
    x = np.asarray(x, dtype=float)
    if len(y) > max_points:
        rng = np.random.default_rng(0)
        idx = np.sort(rng.choice(len(y), size=max_points, replace=False))
        y, x = y[idx], x[idx]
    slope, intercept = (float(v) for v in theilslopes(y, x)[:2])
    return slope, intercept


# Fraction of worst-residual points excluded from the regression by
# _trimmed_theilslopes. 10% is deliberately modest: Theil-Sen already has
# a ~29% breakdown point, so this is a second line of defence against a
# few genuinely broken samples, not the primary robustness mechanism.
_TRIM_FRACTION = 0.10


def _trimmed_theilslopes(y, x, trim_fraction: float = _TRIM_FRACTION, log_fn=None):
    """Two-pass trimmed Theil-Sen: fit once over everything, discard the
    worst `trim_fraction` of points by absolute residual from that fit,
    then re-fit on the rest. Returns the SECOND fit's (slope, intercept).

    This is a one-step trimmed regression -- the same idea as Least
    Trimmed Squares, except the first pass is Theil-Sen rather than least
    squares, which matters: the residual ranking that decides what to
    discard is only trustworthy if the line it's measured against wasn't
    itself dragged off by the very points being judged.

    Trimming affects the FIT only. Callers apply the returned slope to
    every original sample (see thermal_compensate), so nothing is dropped
    from the corrected output -- exactly the same contract
    _theilslopes_capped's subsampling already has.

    A caveat worth keeping in view: on a bridge, large residuals are
    often genuine live-load events rather than bad data, and this cut
    can't tell the two apart. It also can't help with residual structure
    that is time-dependent rather than random -- thermal lag/hysteresis
    between air temperature and structural response shows up as spread
    around the line, and trimming treats that as error rather than the
    signal it is.
    """
    y = np.asarray(y, dtype=float)
    x = np.asarray(x, dtype=float)
    slope0, intercept0 = _theilslopes_capped(y, x)
    if not (0 < trim_fraction < 1) or len(y) < 4:
        return slope0, intercept0

    residual = np.abs(y - (slope0 * x + intercept0))
    keep_n = max(2, int(round(len(residual) * (1.0 - trim_fraction))))
    if keep_n >= len(residual):
        return slope0, intercept0
    kept = np.argsort(residual, kind="stable")[:keep_n]

    slope, intercept = _theilslopes_capped(y[kept], x[kept])
    if log_fn is not None:
        msg = (f"  Trimmed fit: dropped worst {trim_fraction:.0%} by residual "
               f"({len(residual) - keep_n} of {len(residual)} points); "
               f"slope {slope0:.6f} → {slope:.6f}")
        if slope0:
            msg += f" ({(slope - slope0) / slope0:+.2%})"
        log_fn(msg)
    return slope, intercept


def thermal_compensate(time, temperature, strain, log_fn=None):
    """The compensation itself, and nothing else.

    Inputs are three EQUAL-LENGTH, already-aligned arrays -- one
    temperature and one strain value per timestamp, already in their
    correct units (temperature in Celsius, strain in whatever unit
    strain was measured in). No fetching, no merge_asof, no
    Fahrenheit-guessing, no resampling -- those all live in
    _merge_and_compensate/fetch_and_compensate/compensate_from_series,
    which call this once they've done that work.

    No E0 or T0 parameter, on purpose. This function has no calibration
    reference of its own to apply:
      - E0 (a strain zero-offset) belongs to a separate step, done
        BEFORE this function ever sees the data -- see main.py's
        Tools > Calibrate, which subtracts a user-supplied E0 from the
        raw signal and produces a new plot; thermal_compensate() then
        runs on THAT, same as it would on any other strain series.
      - T0 isn't user-supplied at all anymore: the thermal reference is
        the temperature series' OWN MEAN, computed here. This keeps
        strain_comp on the same physical scale as the input strain (at
        the average temperature in the window, the correction is zero)
        without needing an external constant nobody's required to
        supply. A different, deliberately chosen reference temperature
        was the old T0's job; if that's still wanted for a specific
        analysis, subtract (mean_temp - desired_T0) * slope from the
        result afterward -- slope is returned for exactly that.

    Regression: TRIMMED Theil-Sen (see _trimmed_theilslopes) -- Theil-Sen
    (median of pairwise slopes) is already robust to outliers the way
    ordinary least-squares isn't, and on top of that the worst
    _TRIM_FRACTION of points by residual are discarded and the line
    re-fit on the rest. The trim affects the fit only; the resulting
    slope is still applied to every sample below, and mean(temperature)
    below is still over every sample, so the thermal reference stays the
    true window average rather than the surviving subset's.

    Compensation: strain_comp = strain - slope * (temperature - mean(temperature))
    i.e. strain minus the fitted thermal contribution, referenced to the
    average temperature actually observed in this data.

    Note that this compensation is invariant to whether `temperature` is
    Celsius or Fahrenheit: the centring (T - mean(T)) cancels the +32
    offset, and the 1.8 scale factor cancels against the slope, which
    scales by 1/1.8 in the other direction. Only the UNITS of the
    returned slope/intercept change, never strain_comp.

    Parameters
    ----------
    time : array-like, length n
        Timestamps, one per sample. Not used in the regression (which is
        strain vs temperature, not vs time) -- accepted and returned
        because a caller building a chart or CSV from the result needs
        it lined up with strain_comp, and taking it here keeps that
        alignment the function's responsibility rather than the
        caller's.
    temperature : array-like, length n
    strain : array-like, length n
    log_fn : callable or None
        If given, receives one line reporting how many points the
        residual trim discarded and how much the slope moved as a
        result -- so a trim that changes the answer materially is
        visible rather than silent. Optional; nothing is logged when
        omitted.

    Returns
    -------
    time : np.ndarray, length n (float64 Unix seconds if `time` was
        datetime-like, else passed through as given)
    strain_comp : np.ndarray, length n
    slope : float
        Trimmed Theil-Sen slope, strain-units per temperature-unit.
    intercept : float
        Trimmed Theil-Sen intercept -- the fitted strain-vs-temperature
        line's actual y-intercept (fit strain at temperature=0). The real
        regression line through the raw scatter.

    Raises
    ------
    ValueError
        If the three inputs aren't the same length, or fewer than 2
        samples are given (Theil-Sen needs at least 2 points).
    """
    temp_v = np.asarray(temperature, dtype=float)
    strain_v = np.asarray(strain, dtype=float)

    time_arr = np.asarray(time)
    if np.issubdtype(time_arr.dtype, np.datetime64):
        time_v = time_arr.astype("datetime64[ns]").astype(np.int64) / 1e9
    else:
        try:
            time_v = pd.to_datetime(pd.Series(time_arr)).to_numpy(
                dtype="datetime64[ns]").astype(np.int64) / 1e9
        except (TypeError, ValueError):
            time_v = np.asarray(time_arr, dtype=float)

    if not (len(time_v) == len(temp_v) == len(strain_v)):
        raise ValueError(
            f"time/temperature/strain must be the same length, got "
            f"{len(time_v)}/{len(temp_v)}/{len(strain_v)}")
    if len(strain_v) < 2:
        raise ValueError("Need at least 2 samples to fit a regression.")

    slope, intercept = _trimmed_theilslopes(strain_v, temp_v, log_fn=log_fn)
    strain_comp = strain_v - slope * (temp_v - np.mean(temp_v))

    return time_v, strain_comp, slope, intercept
