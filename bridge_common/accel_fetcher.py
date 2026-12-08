"""Acceleration data fetching from the Resensys portal (plot_if_active, DF 32800).

SHARED: edited in 75 Software/bridge_common and copied into Pilot and TER/from_BridgeReport_Codebase by bridge_common/sync_common.py. Do not edit a project copy.

Pilot's main pipeline now fetches acceleration through sensor_data.py (REST
API); Pilot keeps this module for test_run.py and the GUI's
bridge_report_adapter, which wraps fetch_acceleration_axis. TER's
ter_indicators.py calls fetch_acceleration_axis directly with its own report
and reference windows.

Merged from the Pilot and TER copies:
  * request window and returned timestamps go through resensys_time
    (Europe/Athens, DST-correct; a clock time in the input is kept);
  * every request is paced by api_rate_limiter (slot + gap), reports
    success/failure to its circuit breaker, honours Retry-After, and backs
    off exponentially with jitter, capped at MAX_BACKOFF_SECONDS;
  * HTTP 204 (no data) and 4xx (bad request) return None at once, without
    retrying and without counting as an unavailable server;
  * report_batch.note_gave_up() is called once, when the last attempt fails
    on a server (non-4xx) error;
  * the portal username comes from RESENSYS_USERNAME, never the source.
"""
from __future__ import annotations

import os
import random
import time
import warnings
from pathlib import Path

import pandas as pd
import requests
import urllib3

try:  # which site holds a device's data on given days (site_map.py)
    import site_map as _site_map
except ImportError:  # pragma: no cover - sites are then read as given
    _site_map = None

from api_rate_limiter import (MAX_BACKOFF_SECONDS, acquire_slot, is_client_error,
                              note_server_failure, note_success, release_slot,
                              retry_after_seconds, wait_for_gap)
from resensys_hosts import PORTAL_BASE, PORTAL_PLOT_URL, portal_graph_referer
from resensys_time import local_and_utc_range, timestamps_to_site_local

try:  # the shared batch module (report_batch.py); optional so this file runs on its own
    from report_batch import note_gave_up
except ImportError:  # pragma: no cover
    def note_gave_up() -> None:
        pass

try:  # Pilot's data-volume counter; absent in TER, where it is a no-op
    import api_bytes_tracker as _bytes_tracker
except ImportError:  # pragma: no cover
    _bytes_tracker = None

warnings.filterwarnings("ignore", category=urllib3.exceptions.InsecureRequestWarning)

#: Attempts per device/axis on a server error. With the capped backoff the
#: whole ladder spans ~2-3 min (see api_rate_limiter.MAX_BACKOFF_SECONDS).
MAX_ATTEMPTS = 10
#: Upper bound on a server-requested Retry-After wait.
_MAX_RETRY_AFTER_SECONDS = 300.0


def _add_bytes(n: int) -> None:
    if _bytes_tracker is not None:
        _bytes_tracker.add_bytes(n)


def fetch_acceleration_axis(
    session: requests.Session,
    csrf_token: str,
    device_id: str,
    site_id: str,
    axis: str = "HPA-Z",
    start_date: str = "",
    end_date: str = "",
    *,
    username: str | None = None,
) -> pd.DataFrame | None:
    """Fetch acceleration data from Resensys API for a specific axis (HPA-X, HPA-Y, HPA-Z).

    start_date / end_date: 'YYYY-MM-DD' (whole local days) or
    'YYYY-MM-DD HH:MM:SS' (kept as given), in Europe/Athens local time.
    Both are required. Returns a DataFrame with 'time' (naive, site-local)
    and 'value' (mg), or None when there is no data or the fetch failed.
    """
    if not start_date or not end_date:
        raise ValueError("start_date and end_date are required (Pilot_Date_Start / Pilot_Date_Finish)")
    url = PORTAL_PLOT_URL

    # See resensys_time: the previous inline version used a fixed -3 h
    # (Athens summer only, so every winter request was an hour out) and
    # derived end_utc from the end date's midnight, putting the UTC end
    # ~27 h before the local end it was paired with.
    start_local, end_local, start_utc, end_utc = local_and_utc_range(start_date, end_date)
    if _site_map is not None:  # the Bridges API's site may not hold the data
        site_id = _site_map.resolve(site_id, device_id, start_date, end_date, name=None)

    if username is None:
        # The portal account both former copies sent (as wls_raw_charts
        # still does) when the environment names none -- never empty.
        username = os.getenv("RESENSYS_USERNAME") or "Vassilis"

    form_data = {
        'username': username,
        'selected_DID': device_id,
        'selected_SID': site_id,
        'selected_DF': '32800',
        'selected_Q': axis,
        'selected_Unit': 'mg',
        'selected_time_range': f"{start_local} - {end_local}",
        'selected_time_start_utc': start_utc,
        'selected_time_end_utc': end_utc,
        'local_timezone': 'Europe/Athens',
        'left_or_right': '0',
        'new_chart': '1',
        'add_chart': '1',
        'remove_avg': '1',
        'show_alert': '0',
        'median_filter': '0',
        'utc_times': '0',
        'twos_comp': '0',
        'downsample_interval': ''
    }

    headers = {
        'X-CSRFToken': csrf_token,
        'X-Requested-With': 'XMLHttpRequest',
        'Referer': portal_graph_referer(site_id),
        'Origin': PORTAL_BASE,
        'Accept': 'application/json, text/javascript, */*; q=0.01'
    }

    max_attempts = MAX_ATTEMPTS
    sleep_time = 1.0

    for attempt in range(max_attempts):
        try:
            print(f"    Fetching {axis} for device {device_id}... (attempt {attempt + 1}/{max_attempts})")

            acquire_slot()
            try:
                wait_for_gap()
                response = session.post(url, data=form_data, headers=headers, timeout=120, verify=False)
            finally:
                release_slot()
            _add_bytes(len(response.content or b""))

            if response.status_code == 204:
                note_success()  # the server answered; there is just no data
                print("      HTTP 204 (no data) -- skipping retries")
                return None

            response.raise_for_status()
            data = response.json()
            note_success()
        except Exception as e:
            if is_client_error(e):
                # A 4xx is about the request, not the server: retrying it
                # repeats the same bad request, and it is not a give-up.
                print(f"      Client error {e.response.status_code} (not retryable)")
                return None
            note_server_failure()
            print(f"      Error: {e}")
            if attempt < max_attempts - 1:
                # Capped so 10 attempts don't stretch to ~34 min of sleeping
                # against a down server -- see api_rate_limiter. Jitter keeps
                # parallel workers from retrying in lockstep.
                sleep_time = min(sleep_time * 2, MAX_BACKOFF_SECONDS)
                actual_sleep = sleep_time * random.uniform(0.5, 1.5)
                retry_after = retry_after_seconds(e)
                if retry_after is not None:
                    actual_sleep = min(max(actual_sleep, retry_after), _MAX_RETRY_AFTER_SECONDS)
                print(f"      Retrying in {actual_sleep:.1f} seconds...")
                time.sleep(actual_sleep)
            continue

        if 'data_page_json' not in data:
            return None
        raw_x = data.get('raw_x', [])
        raw_y = data.get('raw_y', [])
        if not raw_x or not raw_y:
            return None
        # Site-local, not machine-local: the request above declares
        # local_timezone Europe/Athens, so the response has to be
        # read back in that zone regardless of where this runs.
        timestamps = timestamps_to_site_local(raw_x)
        df = pd.DataFrame({'time': timestamps, 'value': raw_y})
        print(f"      Got {len(df)} points")
        return df

    note_gave_up()  # a batch run sets the bridge aside and redoes it later
    print(f"      Giving up after {max_attempts} attempts")
    return None


def plot_acceleration_chart(
    df: pd.DataFrame,
    sensor_name: str,
    out_path: Path | str,
    axis: str = "HPA-Z",
    dense_threshold: int = 20000,
    annotate_peak: bool = True,
    zero_mean: bool = True,
) -> Path | None:
    """Create a Pilot Bridge-style raw, zero-mean acceleration chart (matches Bimonthly/AccelerationSection)."""
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.dates as mdates
    import matplotlib.pyplot as plt

    df_plot = df.copy()
    # normalize column names (time/timestamp, value/y)
    time_col = (
        "timestamp"
        if "timestamp" in df_plot.columns
        else next(
            (c for c in df_plot.columns if c.lower() in ("time", "timestamp")),
            df_plot.columns[0],
        )
    )
    value_col = next(
        (c for c in df_plot.columns if c.lower() in ("value", "y")),
        df_plot.columns[1],
    )
    df_plot = df_plot.rename(columns={time_col: "timestamp", value_col: "value"})
    df_plot["value"] = pd.to_numeric(df_plot["value"], errors="coerce")
    df_plot = df_plot.dropna(subset=["timestamp", "value"]).sort_values("timestamp")

    if zero_mean:
        df_plot["value"] = df_plot["value"] - df_plot["value"].mean()
    if len(df_plot) > dense_threshold:
        df_plot = df_plot.iloc[::5].copy()

    fig, ax = plt.subplots(figsize=(16, 6), dpi=150)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")
    ax.scatter(
        df_plot["timestamp"],
        df_plot["value"],
        s=4,
        marker=".",
        linewidths=0,
        alpha=0.9,
        color="#cc0000",
    )
    ax.plot(
        df_plot["timestamp"],
        df_plot["value"],
        color="#cc0000",
        linewidth=0.4,
        alpha=0.6,
    )

    if annotate_peak and not df_plot["value"].isna().all():
        peak_idx = df_plot["value"].abs().idxmax()
        peak_time = df_plot.loc[peak_idx, "timestamp"]
        peak_value = df_plot.loc[peak_idx, "value"]
        peak_abs = abs(peak_value)
        ax.scatter([peak_time], [peak_value], color="black", s=25, zorder=5)
        ax.annotate(
            f"max|a| = {peak_abs:.1f} mg",
            xy=(peak_time, peak_value),
            xytext=(0, -24),
            textcoords="offset points",
            ha="center",
            fontsize=15,
            arrowprops=dict(arrowstyle="->", lw=0.8),
        )

    ax.set_xlabel("Time (UTC)", fontsize=17)
    ax.set_ylabel(f"{axis} (mg)", fontsize=17)
    ax.grid(True, which="both", axis="both", alpha=0.3)
    for spine in ax.spines.values():
        spine.set_linewidth(1.2)
    locator = mdates.AutoDateLocator(minticks=6, maxticks=10)
    ax.xaxis.set_major_locator(locator)
    ax.xaxis.set_major_formatter(mdates.ConciseDateFormatter(locator))
    ax.tick_params(axis="both", labelsize=15)
    fig.autofmt_xdate(rotation=0, ha="center")
    fig.tight_layout()

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=150, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print(f"    Chart: {out_path.name}")
    return out_path


def process_bridge_acceleration(
    bridge_name: str,
    sensors: list[dict],
    session: requests.Session,
    csrf_token: str,
    out_dir: Path,
    start_date: str = "",
    end_date: str = "",
) -> Path | None:
    """Fetch acceleration data for all AC sensors and create CSV + charts."""
    if not start_date or not end_date:
        raise ValueError("start_date and end_date are required (Pilot_Date_Start / Pilot_Date_Finish)")
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt

    # Debug: show all sensors
    print(f"  Total sensors passed: {len(sensors)}")
    for s in sensors:
        print(f"    - {s.get('Code_name', s.get('code_name', 'unknown'))}: type={s.get('type', 'unknown')}")

    accel_sensors = [s for s in sensors
                     if 'accelerometer' in s.get('type', '').lower() or '-ac-' in s.get('Code_name', '').lower() or '-ac-' in s.get('code_name', '').lower()]
    print(f"  Acceleration sensors found: {len(accel_sensors)}")
    for s in accel_sensors:
        print(f"    AC: {s.get('Code_name', s.get('code_name'))}")

    if not accel_sensors:
        print(f"  No acceleration sensors for {bridge_name}")
        return None

    print(f"  Processing {len(accel_sensors)} acceleration sensor(s)")
    for i, s in enumerate(accel_sensors):
        print(f"    [{i}] Code_name='{s.get('Code_name')}', code_name='{s.get('code_name')}', device_id='{s.get('device_id')}'")
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    rows = []
    for sensor in accel_sensors:
        code = sensor.get('Code_name', sensor.get('code_name', ''))
        print(f"  Processing sensor: Code_name='{code}'")
        if not code:
            code = sensor.get('device_id', '')
            print(f"  -> Using device_id: '{code}'")
        if not code:
            print("  ! Skipping sensor with no code name or device_id")
            continue
        did = sensor.get('device_id', '')
        sid = sensor.get('site_id', '')
        print(f"  Processing {code}...")

        # Fetch HPA-X, HPA-Y, HPA-Z data. Looked up through the module
        # global on purpose: GUI_Smart_Bridges/bridge_report_adapter.py
        # replaces accel_fetcher.fetch_acceleration_axis to mirror the series.
        for axis in ('HPA-X', 'HPA-Y', 'HPA-Z'):
            df = fetch_acceleration_axis(session, csrf_token, did, sid, axis, start_date, end_date)
            if df is None or df.empty:
                continue

            mean_val = df['value'].mean()
            min_val = df['value'].min()
            max_val = df['value'].max()
            daily_var = max_val - min_val

            rows.append({
                'Αισθητήρας': code,
                'Άξονας': axis,
                'Μέσος όρος (mg)': round(mean_val, 2),
                'Ελάχιστη τιμή (mg)': round(min_val, 2),
                'Μέγιστη τιμή (mg)': round(max_val, 2),
                'Ημερήσια διακύμανση': round(daily_var, 2),
            })

            # Defensive: ensure code is not empty
            if not code or not str(code).strip():
                print("  ! Skipping sensor with empty code after fetch")
                continue
            safe_code = str(code).strip()
            axis_tag = axis.replace('-', '').lower()  # hpax / hpay / hpaz

            # Raw (zero-mean) full-range trace, no peak annotation; stats
            # above are from the raw values. Peak/event charts with max|a|
            # belong to section 1.2.2.
            df_plot = df.copy()
            df_plot['value'] = df_plot['value'] - df_plot['value'].mean()

            fig, ax = plt.subplots(figsize=(12, 6))
            ax.plot(df_plot['time'], df_plot['value'], color='#cc0000', linewidth=1.2, label=axis)
            ax.set_title(f'{safe_code}', fontsize=18, fontweight='bold')
            ax.set_ylabel(f'{axis} (mg)', fontsize=14)
            ax.set_xlabel('Time (UTC)', fontsize=14)
            ax.legend()
            ax.grid(True, color='lightgray', linewidth=0.5)
            ax.spines['top'].set_visible(False)
            ax.spines['right'].set_visible(False)
            plt.tight_layout()
            chart_path = out_dir / f"{safe_code}_{axis_tag}_acceleration.png"
            plt.savefig(chart_path, dpi=150, bbox_inches='tight')
            plt.close(fig)
            print(f"    Chart: {chart_path.name}")

    if not rows:
        return None

    df_stats = pd.DataFrame(rows)
    csv_path = out_dir / f"{bridge_name}_acceleration_stats.csv"
    df_stats.to_csv(csv_path, index=False, encoding='utf-8-sig')
    print(f"  CSV: {csv_path}")
    return csv_path
