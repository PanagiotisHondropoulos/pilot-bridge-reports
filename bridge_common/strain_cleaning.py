"""Cleaning of a raw strain record BEFORE anything is computed from it.

Four things a Resensys strain record does that are not strain, each of
which silently corrupts whatever is computed downstream (a Theil-Sen
thermal fit, a daily mean for Δείκτης 1, a slope over the window), and
none of which any of the pipelines used to look for:

  1. GAPS. The device goes quiet for hours or weeks and the record simply
     resumes. Drawn as one line, matplotlib joins the two ends -- a
     15-day gap becomes a 15-day horizontal "plateau" that looks like a
     stuck sensor. Statistically it's fine (there are no samples in it),
     visually it's a lie, so the plot series gets a NaN at every break.
  2. LEVEL SHIFTS. A re-zero, re-installation or recalibration moves the
     whole signal by hundreds of µε in a minute and it stays there. Not
     an outlier -- every sample after it is "right" -- so despiking never
     sees it, while any fit across it (strain vs temperature, strain vs
     time) is fitting two clusters at different levels. The record is
     split there into independent segments.
  3. SETTLING after a restart. The first hour or two after a long gap,
     and around a level shift, the gauge wanders (AMT-ALYK-SG-03 swung
     from -93 to +225 µε in the half hour around its re-zero). Those
     samples are blanked rather than kept and "corrected".
  4. MIXED SAMPLING. Triggered-burst samples (10-20 Hz for a few seconds)
     leak into the 15-second trend channel. A daily mean weights a
     3-second burst as much as 20 minutes of trend, and every per-sample
     statistic sees a Δt that is wrong. They are separated out.

Despiking is deliberately NOT here. The record is quantised (0.707 µε on
the SG gauges), so any MAD-based detector divides by ~zero on a quiet
hour and flags everything; and once gaps, shifts and settling are
handled, the AMT-ALYK record had no outliers left to find. If a real
despike step is ever needed it belongs after this one, with a floor on
its scale estimate equal to the quantum.

Everything is vectorised numpy/pandas -- the cost on a 150k-sample,
two-month record is well under a second, against a fetch that takes
minutes. Runtime is a hard constraint in the bimonthly generator, so a
per-sample loop must never be introduced here.

Shared like thermal_compensation.py: this file is the GUI's, and an
IDENTICAL copy lives in each report project. Edit here, copy there.
"""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Parameters. Units are relative to the record's own nominal sampling
# interval wherever that makes sense, so the same settings serve a 15 s
# trend channel and a 1 min one.
# ---------------------------------------------------------------------------

# A Δt longer than GAP_FACTOR x the nominal interval is a gap: the line
# breaks there and no statistic straddles it. 4x is far enough above the
# ~1-2 % jitter the server adds (15.15-15.23 s on a 15 s channel) and
# well below anything that means "the device stopped".
GAP_FACTOR = 4.0

# A sample whose spacing to EITHER neighbour is under BURST_FACTOR x the
# nominal interval is part of a burst, not the trend channel. 0.5 keeps
# every 15 s sample (jitter never halves the interval) and catches every
# 0.05-0.1 s burst sample, including the first of a burst.
BURST_FACTOR = 0.5

# A gap at least this long is treated as a restart, i.e. the gauge was
# off and needs time to settle. Shorter gaps are communications drop-outs:
# the line still breaks, but nothing is blanked afterwards.
RESTART_GAP = pd.Timedelta("1h")

# Blanked after a restart, and after a level shift. Two hours is what the
# AMT-ALYK re-zero needed to be entirely inside the blank; a gauge that
# settles faster loses two hours of a two-month record.
SETTLE = pd.Timedelta("2h")

# Level-shift detection compares the median over STEP_WINDOW before a
# candidate instant with the median over STEP_WINDOW after it, on a
# STEP_GRID-resampled copy of the trend channel. Medians make it immune to
# quantisation and to traffic events; an hour is short enough that the
# diurnal thermal cycle (~20 µε over 12 h) contributes only a few µε.
STEP_WINDOW = pd.Timedelta("1h")
STEP_GRID = "1min"

# |median after - median before| above this is a level shift. 50 µε sits
# above anything thermal or live-load does within an hour on these
# bridges and far below a re-zero (AMT-ALYK: ~195 µε).
STEP_THRESHOLD_UE = 50.0

# The 12 May re-zero has its excursion in the half hour BEFORE the level
# settles, so the blank around a step runs from where the detector first
# reacts, or STEP_PRE before the step if that is earlier, to SETTLE after.
STEP_PRE = pd.Timedelta("30min")

# A surviving segment shorter than this is a fragment -- 16 minutes of
# samples a fortnight before the record proper (AMT-ALYK, 27 April), or
# the eight minutes squeezed between a restart's blank and a re-zero's.
# Statistically it is one "day" at an unrelated level, which is exactly
# what a daily mean must not contain, so fragments are dropped and logged.
MIN_SEGMENT = pd.Timedelta("1h")


@dataclass
class CleanResult:
    """What clean_strain() found and what it kept.

    series       the cleaned trend channel, no NaN, sorted, tz-aware UTC.
    plot_series  the same samples with a NaN inserted at every break, so
                 ax.plot() draws each segment separately.
    burst        the samples split off as burst (possibly empty).
    nominal_dt   the record's own sampling interval (median Δt).
    gaps         (last sample before, first sample after) of every gap.
    steps        (instant, jump in µε) of every level shift, jump signed
                 as after - before.
    blanked      (start, end, why) of every range dropped as settling.
    segments     (first, last, n_samples) of each surviving segment.
    n_input      samples handed in, for the log line.
    """
    series: pd.Series
    plot_series: pd.Series
    burst: pd.Series
    nominal_dt: pd.Timedelta
    gaps: list = field(default_factory=list)
    steps: list = field(default_factory=list)
    blanked: list = field(default_factory=list)
    segments: list = field(default_factory=list)
    n_input: int = 0

    @property
    def n_dropped(self) -> int:
        return self.n_input - len(self.series) - len(self.burst)

    def summary(self, max_listed: int = 5) -> list[str]:
        """One log line per finding, in the order they matter to a reader.

        Restarts and level shifts are always listed -- there are few and
        each one matters. Short drop-outs, blanked ranges and segments
        are listed only up to `max_listed` each and otherwise collapsed
        to one line with a count: a flaky link produces hundreds of
        thousands of drop-outs, and printing each once made a single
        bridge's report log 6.4 million lines.
        """
        lines = [f"Cleaning: {self.n_input} samples in, nominal interval "
                 f"{self.nominal_dt.total_seconds():g} s; kept {len(self.series)}, "
                 f"split off {len(self.burst)} burst sample(s), "
                 f"dropped {self.n_dropped} as settling/fragments."]
        restarts = [(a, b) for a, b in self.gaps if (b - a) >= RESTART_GAP]
        dropouts = [(a, b) for a, b in self.gaps if (b - a) < RESTART_GAP]
        settled = {a for a, _b, why in self.blanked if why.startswith("settling")}
        for a, b in restarts:
            # Blanked after it = the device was off; otherwise the trend
            # channel merely paused while the gauge ran at event rate.
            kind = "restart" if b in settled else "trend paused, event-rate samples only"
            lines.append(f"  gap ({kind}): {a:%Y-%m-%d %H:%M} -> {b:%Y-%m-%d %H:%M} UTC, "
                         f"{(b - a).total_seconds() / 3600:.1f} h")
        if len(dropouts) <= max_listed:
            for a, b in dropouts:
                lines.append(f"  gap (drop-out): {a:%Y-%m-%d %H:%M} -> {b:%Y-%m-%d %H:%M} UTC, "
                             f"{(b - a).total_seconds() / 60:.0f} min")
        else:
            total_h = sum((b - a).total_seconds() for a, b in dropouts) / 3600
            lines.append(f"  {len(dropouts)} short drop-outs (< {RESTART_GAP}), "
                         f"{total_h:.1f} h in total -- not listed")
        for t, jump in self.steps:
            lines.append(f"  level shift: {t:%Y-%m-%d %H:%M} UTC, {jump:+.1f} µε "
                         "-- treated as instrumental; segments are NOT joined across it")
        if len(self.blanked) <= max_listed:
            for a, b, why in self.blanked:
                lines.append(f"  blanked: {a:%Y-%m-%d %H:%M} -> {b:%Y-%m-%d %H:%M} UTC ({why})")
        else:
            n_settle = sum(1 for _a, _b, w in self.blanked if not w.startswith("fragment"))
            lines.append(f"  {len(self.blanked)} blanked ranges ({n_settle} settling, "
                         f"{len(self.blanked) - n_settle} fragments) -- not listed")
        if 1 < len(self.segments) <= max_listed:
            lines.append(f"  {len(self.segments)} segments: " + ", ".join(
                f"{a:%m-%d %H:%M}->{b:%m-%d %H:%M} ({n})" for a, b, n in self.segments))
        elif len(self.segments) > max_listed:
            lines.append(f"  {len(self.segments)} segments, longest "
                         f"{max(n for _a, _b, n in self.segments)} samples -- not listed")
        return lines


# ---------------------------------------------------------------------------
# Pieces. Each is usable on its own; clean_strain() runs them in order.
# ---------------------------------------------------------------------------

def _as_series(times, values) -> pd.Series:
    """A sorted, UTC-indexed float Series from whatever the caller has --
    two arrays (the preview pipelines' shape) or an indexed Series."""
    if values is None:
        s = pd.Series(times)
    else:
        s = pd.Series(np.asarray(values, dtype=float), index=pd.to_datetime(pd.Series(times)))
    s = s.astype(float)
    idx = pd.DatetimeIndex(s.index)
    if idx.tz is None:
        idx = idx.tz_localize("UTC")
    s.index = idx.as_unit("ns")
    s = s[~s.index.isna()].sort_index()
    return s[~s.index.duplicated(keep="first")]


def _ns(index) -> np.ndarray:
    """int64 nanoseconds for any DatetimeIndex resolution. .asi8 is in the
    index's own unit (µs on a microsecond index), and every threshold here
    is compared in nanoseconds, so it is normalised once, here."""
    return pd.DatetimeIndex(index).as_unit("ns").asi8


def nominal_interval(index: pd.DatetimeIndex) -> pd.Timedelta:
    """The record's BACKGROUND sampling interval: the Δt that accounts for
    the most recording time, not the most samples.

    The median Δt (what this used to be) is wrong on exactly the records
    that matter: a bridge logger runs 15 s in the background and 1 Hz
    during events, and on a busy road the 1 Hz samples outnumber the
    15 s ones. The median then says 1 s, every ordinary 15 s spacing
    becomes a "gap", each gap costs two hours of "settling", and the
    sub-hour remains are dropped as fragments -- 54 days of data became
    2-4 days on 13 of 16 sensors of one bridge, silently. Weighted by
    the time each interval covers, the 15 s spacing wins by a mile
    (100 000 x 1 s vs 600 000 x 15 s), whatever the sample counts.

    Intervals are binned (0.5 s above one second, 10 ms below) so the
    server's 1-2 % jitter lands in one bin, and intervals of RESTART_GAP
    or longer are left out -- an outage isn't a sampling rate. A record
    with no background channel at all (a pure burst quantity: bursts of
    0.1 s samples minutes apart) comes back with the inter-burst spacing
    as its nominal, so every sample is then "burst" and clean_strain
    keeps nothing -- which its callers treat as "use as received".
    """
    if len(index) < 2:
        return pd.Timedelta(0)
    d = np.diff(_ns(index)) / 1e9
    d = d[(d > 0) & (d < RESTART_GAP.total_seconds())]
    if not len(d):
        return pd.Timedelta(np.median(np.diff(_ns(index))), unit="ns")
    binned = np.where(d >= 1.0, np.round(d / 0.5) * 0.5, np.round(d / 0.01) * 0.01)
    keys, inv = np.unique(binned, return_inverse=True)
    covered = np.bincount(inv, weights=d)
    return pd.Timedelta(float(keys[int(np.argmax(covered))]), unit="s")


def split_burst(s: pd.Series, nominal: pd.Timedelta,
                factor: float = BURST_FACTOR) -> tuple[pd.Series, pd.Series]:
    """(trend, burst): a sample is burst if its spacing to either
    neighbour is under factor x nominal."""
    if len(s) < 3 or nominal <= pd.Timedelta(0):
        return s, s.iloc[0:0]
    dt = np.diff(_ns(s.index)).astype(float)
    limit = nominal.value * factor
    before = np.r_[np.inf, dt]     # spacing to the previous sample
    after = np.r_[dt, np.inf]      # spacing to the next
    is_burst = (before < limit) | (after < limit)
    return s[~is_burst], s[is_burst]


def find_gaps(index: pd.DatetimeIndex, nominal: pd.Timedelta,
              factor: float = GAP_FACTOR) -> list[tuple[pd.Timestamp, pd.Timestamp]]:
    """(last sample before, first sample after) for every Δt > factor x nominal."""
    if len(index) < 2 or nominal <= pd.Timedelta(0):
        return []
    dt = np.diff(_ns(index))
    where = np.flatnonzero(dt > nominal.value * factor)
    return [(index[i], index[i + 1]) for i in where]


def find_steps(s: pd.Series, window: pd.Timedelta = STEP_WINDOW,
               threshold: float = STEP_THRESHOLD_UE, grid: str = STEP_GRID
               ) -> list[tuple[pd.Timestamp, float, pd.Timestamp, pd.Timestamp]]:
    """Level shifts in a trend channel.

    Returns (instant, jump, first_reaction, last_reaction) per shift. The
    two reaction times bound the run of grid points where
    |median(after) - median(before)| exceeded the threshold -- that run is
    what the caller blanks. The jump is the difference of the two levels
    either side of that run, and the instant is where the signal first
    crosses halfway between them: the difference-of-medians is flat for
    half a window either side of a clean step, so its peak would place
    the step anywhere in that plateau, while the halfway crossing lands
    on the grid point where the level actually moved.

    Works on a grid-resampled median copy: cheap, quantisation-proof, and
    a long gap (no samples -> NaN minutes) starves the rolling medians on
    both sides so a level difference ACROSS it is never reported as a
    step -- the gap already splits the record. A drop-out of a few
    minutes leaves the medians intact, so a shift across one is still
    found.
    """
    if len(s) < 4:
        return []
    g = s.resample(grid).median()
    w = max(int(window / pd.Timedelta(grid)), 2)
    need = max(w // 2, 2)
    before = g.rolling(w, min_periods=need).median()
    after = g[::-1].rolling(w, min_periods=need).median()[::-1]
    # before[i] covers (i-w, i]; after[i+1] covers [i+1, i+1+w): the jump
    # is between grid points i and i+1.
    jump = (after.shift(-1) - before)
    mask = jump.abs().gt(threshold).to_numpy()
    if not mask.any():
        return []
    edges = np.diff(np.r_[0, mask.astype(int), 0])
    starts, ends = np.flatnonzero(edges == 1), np.flatnonzero(edges == -1) - 1
    out = []
    for a, b in zip(starts, ends):
        lo, hi = float(before.iloc[a]), float(after.iloc[min(b + 1, len(after) - 1)])
        if not (np.isfinite(lo) and np.isfinite(hi)):
            continue
        run = g.iloc[a:b + 2]
        crossed = (run >= (lo + hi) / 2) if hi > lo else (run <= (lo + hi) / 2)
        instant = run.index[int(np.argmax(crossed.to_numpy()))] if crossed.any() else run.index[0]
        out.append((instant, hi - lo, jump.index[a], jump.index[b]))
    return out


def with_breaks(s: pd.Series, nominal: pd.Timedelta,
                factor: float = GAP_FACTOR) -> pd.Series:
    """The same samples plus a NaN at the midpoint of every gap, so a line
    plot stops at one end and restarts at the other. Recomputed from the
    cleaned series' own Δt, so every removed range becomes a break too."""
    gaps = find_gaps(s.index, nominal, factor)
    if not gaps:
        return s
    mids = pd.DatetimeIndex([a + (b - a) / 2 for a, b in gaps])
    nan = pd.Series(np.nan, index=mids.as_unit("ns"))
    return pd.concat([s, nan]).sort_index()


# ---------------------------------------------------------------------------
# The pass itself
# ---------------------------------------------------------------------------

def clean_strain(times, values=None, *, gap_factor: float = GAP_FACTOR,
                 burst_factor: float = BURST_FACTOR,
                 restart_gap: pd.Timedelta = RESTART_GAP,
                 settle: pd.Timedelta = SETTLE,
                 step_window: pd.Timedelta = STEP_WINDOW,
                 step_threshold: float = STEP_THRESHOLD_UE,
                 min_segment: pd.Timedelta = MIN_SEGMENT,
                 stitch: bool = False,
                 log_fn=None) -> CleanResult:
    """Run the four steps in order and return everything found.

    Accepts (times, values) or a single indexed Series. Order matters:
    bursts are split off first (they'd otherwise look like tiny gaps to
    the gap detector and pull the resampled medians), then gaps, then
    level shifts on the trend channel, then the blanking that both of
    those imply.

    stitch=False (the default) keeps every segment at its own measured
    level, so a re-zero shows as a step the reader can see. stitch=True
    subtracts each detected jump from everything after it, giving one
    continuous series -- right when a shift is known to be instrumental,
    wrong when it isn't, which is why it is opt-in.
    """
    s = _as_series(times, values)
    n_in = len(s)
    if n_in < 2:
        return CleanResult(s, s, s.iloc[0:0], pd.Timedelta(0), n_input=n_in)

    nominal = nominal_interval(s.index)
    trend, burst = split_burst(s, nominal, burst_factor)
    # The nominal interval is re-derived on the trend channel alone: on a
    # record that is mostly burst it would otherwise be the burst spacing.
    nominal = nominal_interval(trend.index)

    gaps = find_gaps(trend.index, nominal, gap_factor)
    steps = find_steps(trend, step_window, step_threshold)

    # A restart is a hole in the RAW record -- no samples of any kind --
    # not a hole in the trend channel. A long 1 Hz event capture takes
    # every 15 s sample inside it along into the burst channel (they
    # are within a second of a burst sample), leaving an hours-long hole
    # in the trend; the gauge never stopped, so nothing settles and
    # nothing is blanked. The hole still breaks the line and the
    # segments, like any gap.
    raw_gaps = {a for a, b in find_gaps(s.index, nominal, gap_factor) if (b - a) >= restart_gap}
    blanks: list[tuple[pd.Timestamp, pd.Timestamp, str]] = []
    for a, b in gaps:
        if (b - a) >= restart_gap and a in raw_gaps:
            blanks.append((b, b + settle, "settling after restart"))
    for t, jump, first, _last in steps:
        blanks.append((min(first, t - STEP_PRE), t + settle, f"level shift {jump:+.0f} µε"))

    keep = np.ones(len(trend), dtype=bool)
    idx = trend.index
    for a, b, _why in blanks:
        keep &= ~((idx >= a) & (idx <= b))
    cleaned = trend[keep]

    # Segments: maximal runs between breaks of what survived, so a blanked
    # range and a gap both end one segment and start the next. Then the
    # fragments go: a segment shorter than min_segment is dropped whole
    # and recorded as a blank, and the segment list is what remains.
    def _segments(series: pd.Series) -> list:
        if series.empty:
            return []
        breaks = find_gaps(series.index, nominal, gap_factor)
        bounds = [series.index[0]] + [b for _a, b in breaks]
        ends = [a for a, _b in breaks] + [series.index[-1]]
        return [(a, b, int(((series.index >= a) & (series.index <= b)).sum()))
                for a, b in zip(bounds, ends)]

    for a, b, n in _segments(cleaned):
        if (b - a) < min_segment:
            blanks.append((a, b, f"fragment: {n} samples, shorter than "
                                 f"{min_segment.total_seconds() / 60:g} min"))
            cleaned = cleaned[(cleaned.index < a) | (cleaned.index > b)]
    segments = _segments(cleaned)

    if stitch and steps:
        cleaned = cleaned.copy()
        for t, jump, _f, _l in steps:
            cleaned[cleaned.index > t] -= jump

    result = CleanResult(
        series=cleaned,
        plot_series=with_breaks(cleaned, nominal, gap_factor),
        burst=burst, nominal_dt=nominal,
        gaps=gaps, steps=[(t, j) for t, j, _f, _l in steps],
        blanked=blanks, segments=segments, n_input=n_in)
    if log_fn is not None:
        for line in result.summary():
            log_fn(f"  {line}")
    return result


def clean_frame(df: pd.DataFrame, time_col: str = "timestamp", value_col: str = "strain",
                **kwargs) -> tuple[pd.DataFrame, CleanResult]:
    """The report projects' shape: a DataFrame with a timestamp column and a
    value column in, the same DataFrame restricted to the kept samples out
    (other columns preserved, original order), plus the CleanResult."""
    result = clean_strain(df[time_col].to_numpy(), df[value_col].to_numpy(float), **kwargs)
    t = pd.DatetimeIndex(pd.to_datetime(df[time_col]))
    if t.tz is None:
        t = t.tz_localize("UTC")
    keep = t.as_unit("ns").isin(result.series.index)
    return df[keep].reset_index(drop=True), result
