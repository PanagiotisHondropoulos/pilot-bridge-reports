"""Guard rails around strain_cleaning for the report projects.

This file is IDENTICAL in bimonthly-bridge-reports-main and
pilot-bridge-reports-mf (the Bimonthly test suite checks). It does not change
strain_cleaning -- that module is mirrored in the GUI and owned there -- it
decides, cheaply and before cleaning runs, whether cleaning can be trusted on
a given record, and it keeps the cleaning log readable.

cleaning_applicable(timestamps) -> (ok, nominal_s, coverage_s)
    strain_cleaning takes the MEDIAN sample interval as the nominal one. The
    bridge strain loggers run a slow background rate (15 s) and switch to
    1 Hz during events; when the 1 Hz bursts hold more than half the samples
    the median says 1 s, every ordinary 15 s spacing becomes a "gap", each
    gap drops two hours of "settling" and the sub-hour remains are blanked as
    fragments. On ΑΜΘ_001_ΣΤΑ that turned 54 days of data into 2-4 for 13 of
    16 sensors -- silently, and Δείκτης 1 was then judged on those days.
    `coverage_s` is the interval that accounts for the most recording TIME
    (intervals binned to 0.5 s, weighted by their own length), i.e. the
    background rate. When it exceeds GAP_FACTOR x nominal the module's gap
    threshold sits below the sensor's normal spacing and its output cannot be
    used; the caller keeps the uncleaned record and says so.
    The lasting fix is in strain_cleaning.nominal_interval: weigh intervals
    by time covered, not by sample count.

cleaning_log_lines(cleaning) -> list[str]
    cleaning.summary() with the drop-out and fragment floods collapsed to one
    line each: a record with a flaky link has hundreds of thousands of short
    drop-outs, and printing each made a single bridge's log 6.4 million lines.
"""
from __future__ import annotations

import pandas as pd

from strain_cleaning import GAP_FACTOR, RESTART_GAP, nominal_interval

CLEANING_LOG_MAX_LISTED = 5


def skip_message(sensor: str, nominal_s: float, coverage_s: float) -> str:
    return (f"! cleaning SKIPPED for {sensor}: the record's background spacing is {coverage_s:g} s "
            f"but strain_cleaning's nominal-interval estimate is {nominal_s:g} s (1 Hz event bursts "
            f"outnumber the {coverage_s:g} s samples), so its gap threshold of {GAP_FACTOR * nominal_s:g} s "
            f"would treat normal sampling as gaps and discard most days. Using the uncleaned record; "
            f"strain_cleaning.nominal_interval needs to weigh intervals by time covered, not by sample count.")


def cleaning_applicable(timestamps) -> tuple[bool, float, float]:
    """Can strain_cleaning's gap logic be trusted on this record? See module doc."""
    # as_unit("ns"): nominal_interval reads .asi8 as nanoseconds, so a
    # microsecond-resolution index would come back 1000x too small.
    t = pd.DatetimeIndex(pd.to_datetime(timestamps)).sort_values().as_unit("ns")
    if len(t) < 3:
        return True, float("nan"), float("nan")
    nominal = nominal_interval(t).total_seconds()
    d = pd.Series(t).diff().dt.total_seconds().dropna()
    d = d[(d > 0) & (d < RESTART_GAP.total_seconds())]
    if d.empty or not nominal or nominal <= 0:
        return True, nominal, float("nan")
    binned = (d / 0.5).round() * 0.5
    coverage = float(d.groupby(binned).sum().idxmax())
    return coverage <= GAP_FACTOR * nominal, nominal, coverage


def cleaning_log_lines(cleaning) -> list[str]:
    """cleaning.summary() with the two floods collapsed."""
    lines = cleaning.summary()
    kept: list[str] = []
    for prefix, label in (("gap (drop-out)", "short drop-outs"), ("blanked:", "blanked ranges")):
        flood = [ln for ln in lines if ln.lstrip().startswith(prefix)]
        if len(flood) > CLEANING_LOG_MAX_LISTED:
            lines = [ln for ln in lines if not ln.lstrip().startswith(prefix)]
            if prefix.startswith("gap"):
                hours = sum((b - a).total_seconds() / 3600 for a, b in cleaning.gaps if (b - a) < RESTART_GAP)
                kept.append(f"  {len(flood)} {label} (< {RESTART_GAP}), {hours:.1f} h in total -- not listed")
            else:
                kept.append(f"  {len(flood)} {label} (settling / fragments) -- not listed")
    return lines[:1] + kept + lines[1:]
