"""
Deformation report section (1.1.1) using the AJAX `plot_if_active` endpoint
of the Greek Resensys portal.

SHARED: edited in 75 Software/bridge_common and copied into Pilot and TER/from_BridgeReport_Codebase by bridge_common/sync_common.py. Do not edit a project copy.

Status per project:
  * Pilot: no longer used by the main pipeline (replaced by sensor_data.py,
    which uses the REST API and avoids duplicate data fetching); kept for
    standalone use and for GUI_Smart_Bridges/bridge_report_adapter.py, which
    wraps DeformationReportSection.fetch_sensor_data_from_resensys.
  * TER: TER/ter_indicators.py builds a DeformationReportSection with
    __new__ and calls fetch_sensor_data_from_resensys directly for the
    strain series of Δείκτης 1, over an explicit (start, end) window
    passed as `date_override`.

Request pacing and retry go through the shared api_rate_limiter; request
windows and returned timestamps go through resensys_time (Europe/Athens,
DST-aware). There is no private rate limiter in this module.
"""

from __future__ import annotations

import json
import os
import re
import sys
import threading
import time
from pathlib import Path
try:  # which site holds a device's data on given days (site_map.py)
    import site_map as _site_map
except ImportError:  # pragma: no cover - sites are then read as given
    _site_map = None

# This module is a copy in <project>/bridge_common; files it looks for by
# path belong to the project, one folder up.
_HERE = Path(__file__).resolve().parent
PROJECT_DIR = _HERE.parent if _HERE.name == "bridge_common" else _HERE

import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import pandas as pd
import requests

from api_rate_limiter import (acquire_slot, is_client_error, note_server_failure, note_success,
                              release_slot, retry_after_seconds, wait_for_gap)
from bridge_info import resensys_login
from resensys_hosts import BRIDGES_API_URL, PORTAL_BASE, PORTAL_PLOT_URL, portal_graph_referer
from resensys_time import local_and_utc_range, timestamps_to_site_local


def _portal_username() -> str:
    """The portal user name sent as the `username` form field. It comes
    from bridge_info (which reads the environment / secrets/.env), falling
    back to the RESENSYS_USERNAME environment variable -- never from this
    file. Resolved at call time, so a value set after import still counts."""
    try:
        import bridge_info
        name = getattr(bridge_info, "RESENSYS_USERNAME", "") or ""
    except ImportError:  # pragma: no cover
        name = ""
    return name or os.getenv("RESENSYS_USERNAME", "")


try:  # Pilot ships temp_utils; TER/from_BridgeReport_Codebase does not
    from temp_utils import detect_and_convert_celsius
except ImportError:  # pragma: no cover
    def detect_and_convert_celsius(df, *, sensor_name="", bridge_name="", value_field=None):
        """Minimal stand-in for temp_utils.detect_and_convert_celsius that
        honours only a DECLARED unit (the only way this module calls it).
        Returns (converted_df, unit_the_data_arrived_in)."""
        if df is None or df.empty:
            return df, "C"
        field = value_field or ""
        unit = field[field.rfind("(") + 1:field.rfind(")")].strip().upper() if "(" in field and ")" in field else ""
        result = df.copy()
        if unit == "F":
            result["value"] = (pd.to_numeric(result["value"], errors="coerce") - 32.0) * 5.0 / 9.0
            return result, "F"
        if unit == "K":
            result["value"] = pd.to_numeric(result["value"], errors="coerce") - 273.15
            return result, "K"
        return result, "C"

try:  # the shared batch module (report_batch.py); optional so this file runs on its own
    from report_batch import note_gave_up
except ImportError:  # pragma: no cover
    def note_gave_up() -> None:
        pass


class DeformationReportSection:
    """Handles section 1.1.1 - Καταγραφές παραμόρφωσης (Deformation Records)"""

    def __init__(self, bridges_file: Path | str | None = None):
        # Bridge name from bridges.txt next to this script (a relative path;
        # it was once an absolute path on one developer's Windows machine).
        # A missing default file gives an empty bridge name; an explicitly
        # passed `bridges_file` must exist.
        if bridges_file:
            with open(Path(bridges_file), 'r', encoding='utf-8-sig') as f:
                bridge_name = f.read().strip()
        else:
            bridges_txt = PROJECT_DIR / 'bridges.txt'
            if bridges_txt.exists():
                bridge_name = bridges_txt.read_text(encoding='utf-8-sig').strip()
            else:
                bridge_name = ''
        print(f"Bridge name: {bridge_name}")
        self.bridge_name = bridge_name
        # (start, end) as 'YYYY-MM-DD' (or 'YYYY-MM-DD HH:MM:SS') strings to
        # fetch instead of each sensor's own pilot dates; None means "use the
        # pilot dates". See fetch_sensor_data_from_resensys.
        self.date_override: tuple[str, str] | None = None
        self.api_url = f"{BRIDGES_API_URL}?code_name={bridge_name}"
        self.resensys_url = PORTAL_PLOT_URL
        self.sensor_data = []
        self.stats_data = []
        self.temp_stats_data = []
        self.acceleration_stats_data = []

        # Date range configuration - populated from API sensor data. Empty on
        # purpose: a sensor with no pilot dates raises rather than silently
        # fetching some stale hard-coded window.
        self.date_config = {
            "Finish_time": "04:11:00",
            "Pilot_Date_Start": "",
            "Pilot_Date_Finish": ""
        }

        # Resensys settings (credentials live in bridge_info / environment)
        self.username = _portal_username()
        self.session = None
        self.csrf_token = None
        # Use safe_filename to ensure folder name matches what main.py expects
        safe_bridge = re.sub(r"[^a-zA-Z0-9_\-.]+", "_", bridge_name)
        self.output_dir = Path('graphs') / safe_bridge
        self.output_dir.mkdir(parents=True, exist_ok=True)

    def fetch_sensor_info(self):
        """Fetch sensor information from the API"""
        try:
            print("Fetching sensor information from API...")
            response = requests.get(self.api_url, timeout=30)
            response.raise_for_status()

            data = response.json()

            # Collect all sites - handle both flat {"sites": [...]} and nested {"regions": [...]}
            all_sites = []
            if "sites" in data:
                all_sites = data["sites"]
            elif "regions" in data:
                for region in data["regions"]:
                    for bridge in region.get("bridges", []):
                        all_sites.extend(bridge.get("sites", []))
            else:
                raise ValueError(f"Unexpected API response structure. Keys: {list(data.keys())}")

            # Extract sensor information - sensors are nested inside sites
            sensors = []
            for site in all_sites:
                site_id = site.get("site_id")
                if "sensors" in site:
                    for sensor in site["sensors"]:
                        if all(key in sensor for key in ["Code_name", "device_id"]):
                            sensor_info = {
                                "code_name": sensor["Code_name"],
                                "site_id": site_id,
                                "device_id": sensor["device_id"],
                                "type": sensor.get("type", ""),
                                "pilot_date_start": sensor.get("Pilot_Date_Start", ""),
                                "pilot_date_finish": sensor.get("Pilot_Date_Finish", ""),
                                "e0": sensor.get("e0"),
                                "t0": sensor.get("t0"),
                            }
                            sensors.append(sensor_info)

            print(f"Found {len(sensors)} sensors")
            self.sensor_data = sensors
            return sensors

        except requests.exceptions.RequestException as e:
            print(f"Error fetching sensor data: {e}")
            return []
        except json.JSONDecodeError as e:
            print(f"Error parsing JSON response: {e}")
            return []
        except Exception as e:
            print(f"Unexpected error: {e}")
            return []

    def login_resensys(self):
        """Login to Resensys via bridge_info.resensys_login (GET /login -> POST /login/)."""
        self.session, self.csrf_token = resensys_login()
        print(f"  Login OK. csrftoken: {self.csrf_token[:10]}...")
        return True

    def _request_window(self, sensor):
        """(start, end) strings for one sensor's request.

        An explicit `date_override` (set by a caller such as TER or the GUI)
        wins over both the sensor's own pilot dates and date_config. Read via
        getattr because callers (TER/ter_indicators._strain_fetcher) build
        this object with __new__ and set attributes by hand, so __init__ may
        never have run.
        """
        override = getattr(self, 'date_override', None)
        if override and override[0] and override[1]:
            return override[0], override[1]
        date_config = getattr(self, 'date_config', None) or {}
        start_date = sensor.get('pilot_date_start') or date_config.get('Pilot_Date_Start')
        end_date = sensor.get('pilot_date_finish') or date_config.get('Pilot_Date_Finish')
        if not start_date or not end_date:
            raise ValueError(f"Missing pilot dates for sensor {sensor.get('device_id')}")
        return start_date, end_date

    def _build_form_data(self, sensor, measurement_type, unit):
        """The plot_if_active form for one sensor/quantity (no network)."""
        start_date, end_date = self._request_window(sensor)
        # Timezone-correct window: Europe/Athens is UTC+3 only in summer
        # (EEST) and UTC+2 in winter, and the UTC end must be the SAME
        # instant as the 23:59:59 local end. See resensys_time.
        start_local, end_local, start_utc, end_utc = local_and_utc_range(start_date, end_date)
        site_id = sensor['site_id']
        if _site_map is not None:  # the Bridges API's site may not hold the data
            site_id = _site_map.resolve(site_id, sensor['device_id'], start_date, end_date, name=sensor.get('Code_name'))
        return {
            'username': getattr(self, 'username', None) or _portal_username(),
            'selected_DID': sensor['device_id'],
            'selected_SID': site_id,
            'selected_DF': '3002',  # Data format for strain
            'selected_Q': measurement_type,
            'selected_Unit': unit,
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

    @staticmethod
    def _parse_plot_response(data):
        """plot_if_active JSON -> DataFrame(time, value) in site-local time,
        or None when the response carries no data."""
        if data is None:
            return None
        if 'data_page_json' not in data:
            print(f"    No data_page_json in response. Keys: {list(data.keys())}")
            return None

        json.loads(data['data_page_json'])  # validates the page payload
        raw_x = data.get('raw_x', [])
        raw_y = data.get('raw_y', [])

        if not raw_x or not raw_y:
            print(f"    Empty data arrays")
            return None

        # Epoch seconds -> naive Europe/Athens datetimes (site-local, not
        # machine-local). See resensys_time.
        timestamps = timestamps_to_site_local(raw_x)

        return pd.DataFrame({
            'time': timestamps,
            'value': raw_y
        })

    def fetch_sensor_data_from_resensys(self, sensor, measurement_type="Strain-xx-high_rate", unit="us"):
        """Fetch sensor data from Resensys API (requires login_resensys first).

        Positional (sensor, measurement_type, unit) order is relied on by
        GUI_Smart_Bridges/bridge_report_adapter.py, which replaces this
        method with a wrapper of the same signature.
        """
        site_id = sensor['site_id']
        form_data = self._build_form_data(sensor, measurement_type, unit)

        try:
            print(f"  Fetching {measurement_type} data for {sensor['code_name']}...")
            headers = {
                'X-CSRFToken': self.csrf_token,
                'X-Requested-With': 'XMLHttpRequest',
                'Referer': portal_graph_referer(site_id),
                'Origin': PORTAL_BASE,
                'Accept': 'application/json, text/javascript, */*; q=0.01'
            }
            resensys_url = getattr(self, 'resensys_url', None) or PORTAL_PLOT_URL

            # Rate limiting via shared api_rate_limiter
            max_attempts = 3
            retry_sleep = 1
            data = None
            for attempt in range(max_attempts):
                try:
                    acquire_slot()
                    try:
                        wait_for_gap()
                        response = self.session.post(resensys_url, data=form_data, headers=headers,
                                                     timeout=60, verify=False)
                    finally:
                        release_slot()

                    if response.status_code == 204:
                        print(f"    HTTP 204 (no data) for {measurement_type}")
                        note_success()
                        return None
                    if response.status_code >= 400 and response.status_code < 500:
                        print(f"    Client error {response.status_code} (not retryable)")
                        return None

                    response.raise_for_status()

                    # An empty 200 body means "nothing to plot", like a 204.
                    if not response.text or response.text.strip() == '':
                        print(f"    Empty response from Resensys")
                        note_success()
                        return None
                    try:
                        data = response.json()
                    except ValueError as e:  # json.JSONDecodeError is a ValueError
                        print(f"    JSON decode error: {e}")
                        print(f"    Response text (first 200 chars): {response.text[:200]}")
                        raise  # retried as a server fault below
                    note_success()
                    break
                except Exception as e:
                    if not is_client_error(e):
                        note_server_failure()
                    if attempt < max_attempts - 1:
                        print(f"    Retry {attempt + 1}/{max_attempts} for {measurement_type}: {e}")
                        retry_after = retry_after_seconds(e)
                        if retry_after is not None:
                            time.sleep(min(max(retry_sleep, retry_after), 300.0))
                        else:
                            time.sleep(retry_sleep)
                        retry_sleep *= 2
                    else:
                        print(f"    Error fetching data after {max_attempts} attempts: {e}")
                        if not is_client_error(e):
                            note_gave_up()  # a batch run sets the bridge aside and redoes it later
                        return None

            df = self._parse_plot_response(data)
            if df is not None:
                print(f"    Got {len(df)} data points")
            return df

        except Exception as e:
            print(f"    Error fetching data: {e}")
            return None

    def calculate_stats(self, df):
        """Calculate statistics from sensor DataFrame"""
        if df is None or df.empty:
            return None

        return {
            'mean': df['value'].mean(),
            'min': df['value'].min(),
            'max': df['value'].max(),
            'std': df['value'].std(),
            'daily_variation': df['value'].max() - df['value'].min()
        }

    def process_sensor_data(self):
        """Process sensor data from Resensys API"""
        print("Fetching sensor data from Resensys...")

        stats_list = []
        temp_stats_list = []

        # Process strain gauge sensors
        print(f"  Sensor types found: {[s.get('type','') for s in self.sensor_data]}")
        print(f"  Sensor codes found: {[s.get('code_name','') for s in self.sensor_data]}")
        for sensor in self.sensor_data:
            sensor_type = sensor.get('type', '').lower()
            code_name = sensor.get('code_name', '').lower()
            # Accept 'strain', 'sg', or code_name containing '-sg-'
            is_strain = sensor_type in ('strain', 'sg') or '-sg-' in code_name or 'strain' in sensor_type
            if not is_strain:
                print(f"  Skipping {sensor.get('code_name','')} (type={sensor_type}) - not strain")
                continue

            print(f"\nProcessing {sensor['code_name']}...")

            # Fetch strain data
            df_strain = self.fetch_sensor_data_from_resensys(
                sensor,
                measurement_type="Strain-xx-high_rate",
                unit="us"
            )

            if df_strain is not None and not df_strain.empty:
                print(f"    Strain data sample: min={df_strain['value'].min():.2f}, max={df_strain['value'].max():.2f}, mean={df_strain['value'].mean():.2f}")
                # Calculate stats
                stats = self.calculate_stats(df_strain)
                if stats:
                    stats['sensor'] = sensor['code_name']
                    stats['site_id'] = sensor['site_id']
                    stats['device_id'] = sensor['device_id']
                    stats['data'] = df_strain
                    stats['type'] = 'strain'
                    stats_list.append(stats)

                    # Create strain chart
                    self.create_strain_chart(df_strain, sensor, stats)

            # Fetch temperature data for the same sensor. Requested in F so
            # the unit of the answer is known whether or not the endpoint
            # honours selected_Unit (it answers in F regardless), then
            # converted to Celsius here.
            df_temp = self.fetch_sensor_data_from_resensys(
                sensor,
                measurement_type="Internal Temperature",
                unit="F"
            )

            if df_temp is not None and not df_temp.empty:
                df_temp_c, detected_unit = detect_and_convert_celsius(
                    df_temp,
                    sensor_name=sensor.get("code_name", ""),
                    bridge_name=self.bridge_name,
                    value_field="Internal Temperature(F)",
                )
                temp_stats = self.calculate_stats(df_temp_c)
                if temp_stats:
                    temp_stats["sensor"] = sensor["code_name"]
                    temp_stats["site_id"] = sensor["site_id"]
                    temp_stats["device_id"] = sensor["device_id"]
                    temp_stats["data"] = df_temp_c
                    temp_stats["type"] = "temperature"
                    temp_stats_list.append(temp_stats)
                    # create_temperature_chart takes the Fahrenheit frame
                    self.create_temperature_chart(df_temp, sensor, temp_stats)

        self.stats_data = stats_list
        self.temp_stats_data = temp_stats_list
        print(f"\nProcessed {len(stats_list)} strain gauge sensors")
        print(f"Processed {len(temp_stats_list)} temperature sensors")

        return stats_list

    def generate_table(self):
        """Generate the statistics table for section 1.1.1"""
        print("\n" + "="*100)
        print("1.1.1 Καταγραφές παραμόρφωσης")
        print("="*100)

        if not self.stats_data:
            print("No sensor data available for table generation")
            return

        # Print table header
        print(f"{'Αισθητήρας':<20} {'Μέσος όρος (με)':<15} {'Ελάχιστη τιμή (με)':<18} {'Μέγιστη τιμή (με)':<18} {'Ημερήσια διακύμανση':<18}")
        print("-" * 100)

        # Print table rows
        for stat in self.stats_data:
            sensor_name = stat['sensor']
            mean_val = stat['mean']
            min_val = stat['min']
            max_val = stat['max']
            daily_variation = stat['daily_variation']

            print(f"{sensor_name:<20} {mean_val:>14.2f} {min_val:>17.2f} {max_val:>17.2f} {daily_variation:>17.2f}")

        print("="*100)
        print()

    def create_strain_chart(self, df, sensor, stats):
        """Create strain chart matching the example style"""
        fig, ax = plt.subplots(figsize=(12, 6))
        fig.patch.set_facecolor('white')
        ax.set_facecolor('white')

        sensor_name = sensor['code_name']

        # Raw strain data - no ε0 subtraction for section 1.1.1
        values = df['value'].copy()

        # Apply rolling average (2-sample window at ~hourly sampling)
        rolling_window = 2
        values_ma = values.rolling(rolling_window, min_periods=1, center=True).mean()

        # Plot raw (grey) and rolling mean (blue)
        ax.plot(df['time'], values, color='#d1d5db', linewidth=0.8,
                label='Raw')
        ax.plot(df['time'], values_ma, color='#0066cc', linewidth=1.4,
                label='Κυλιόμενος μέσος')

        # No title - moved to caption
        # Y-axis label
        ax.set_ylabel('Strain-xx-high_rate(us)', fontsize=16)
        ax.set_xlabel('Time', fontsize=16)

        # Set tick label sizes
        ax.tick_params(axis='both', labelsize=12)

        # Grid
        ax.grid(True, which='major', axis='y', color='lightgray', linewidth=0.5, alpha=0.5)
        ax.grid(True, which='major', axis='x', color='lightgray', linewidth=0.5, alpha=0.5)
        ax.set_axisbelow(True)

        # X-axis formatting like example (shows dates like "15", "22", "Dec")
        locator = mdates.AutoDateLocator()
        ax.xaxis.set_major_locator(locator)
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%d'))
        ax.xaxis.set_minor_locator(mdates.MonthLocator())
        ax.xaxis.set_minor_formatter(mdates.DateFormatter('%b'))

        ax.legend(fontsize=12, loc='best')

        # Add frame (box) around the plot
        for spine in ax.spines.values():
            spine.set_linewidth(1.2)

        plt.tight_layout()

        filename = self.output_dir / f"{sensor_name}_strain.png"
        plt.savefig(filename, dpi=150, bbox_inches='tight')
        plt.close()

        print(f"    Saved strain chart: {filename.name}")

    def create_temperature_chart(self, df, sensor, stats):
        """Create temperature chart. `df` is the frame as fetched, in
        Fahrenheit; it is plotted in Celsius."""
        fig, ax = plt.subplots(figsize=(12, 6))
        fig.patch.set_facecolor('white')
        ax.set_facecolor('white')

        sensor_name = sensor['code_name']

        # Convert Fahrenheit to Celsius
        temp_celsius = (df['value'] - 32) * 5 / 9

        # Convert time to numerical values starting from 0
        time_numeric = (df['time'] - df['time'].min()).dt.total_seconds() / 86400  # Convert to days

        # Plot data
        ax.plot(time_numeric, temp_celsius, color='#0066cc', linewidth=1.2)

        # No title - moved to caption
        # Y-axis label
        ax.set_ylabel('Internal Temperature (°C)', fontsize=16)
        ax.set_xlabel('Time (days)', fontsize=16)

        # Set tick label sizes
        ax.tick_params(axis='both', labelsize=12)

        # Grid
        ax.grid(True, which='major', axis='y', color='lightgray', linewidth=0.5, alpha=0.5)
        ax.grid(True, which='major', axis='x', color='lightgray', linewidth=0.5, alpha=0.5)
        ax.set_axisbelow(True)

        # Set X-axis to start from 0
        ax.set_xlim(left=0)

        # Add frame (box) around the plot
        for spine in ax.spines.values():
            spine.set_linewidth(1.2)

        plt.tight_layout()

        filename = self.output_dir / f"{sensor_name}_temperature.png"
        plt.savefig(filename, dpi=150, bbox_inches='tight')
        plt.close()

        print(f"    Saved temperature chart: {filename.name}")

    def show_chart_locations(self):
        """Show where the charts were created"""
        print("\nChart Locations:")
        print("="*50)

        if self.output_dir.exists():
            print(f"Charts saved in: {self.output_dir.absolute()}")

            chart_files = list(self.output_dir.glob('*.png'))
            if chart_files:
                print(f"Found {len(chart_files)} chart files:")
                for chart in sorted(chart_files):
                    print(f"  - {chart.name}")
            else:
                print("No chart files found.")
        else:
            print("Charts directory not found.")

        print("="*50)

    def save_stats_csv(self):
        """Save strain stats to CSV in the output dir for later use in report tables."""
        if not self.stats_data:
            return
        rows = [
            {
                'Αισθητήρας': s['sensor'],
                'Μέσος όρος (με)': round(s['mean'], 3),
                'Ελάχιστη τιμή (με)': round(s['min'], 3),
                'Μέγιστη τιμή (με)': round(s['max'], 3),
                'Ημερήσια διακύμανση': round(s['daily_variation'], 3),
            }
            for s in self.stats_data
        ]
        df = pd.DataFrame(rows)
        # Use safe filename for CSV to match folder naming
        safe_name = re.sub(r"[^a-zA-Z0-9_\-.]+", "_", self.bridge_name)
        csv_path = self.output_dir / f"{safe_name}_strain_stats.csv"
        df.to_csv(csv_path, index=False, encoding='utf-8-sig')
        print(f"    Saved stats CSV: {csv_path}")
        return csv_path

    def save_temperature_stats_to_csv(self):
        """Save temperature statistics to CSV for section 1.1.2"""
        if not getattr(self, 'temp_stats_data', None):
            print("    No temperature stats data to save")
            return None

        rows = [
            {
                'Αισθητήρας': s['sensor'],
                'Μέσος όρος (°C)': round(s['mean'], 3),
                'Ελάχιστη τιμή (°C)': round(s['min'], 3),
                'Μέγιστη τιμή (°C)': round(s['max'], 3),
                'Ημερήσια διακύμανση (°C)': round(s['daily_variation'], 3),
            }
            for s in self.temp_stats_data
        ]
        df = pd.DataFrame(rows)
        # Use safe filename for CSV to match folder naming
        safe_name = re.sub(r"[^a-zA-Z0-9_\-.]+", "_", self.bridge_name)
        csv_path = self.output_dir / f"{safe_name}_temperature_stats.csv"
        df.to_csv(csv_path, index=False, encoding='utf-8-sig')
        print(f"    Saved temperature stats CSV: {csv_path}")
        return csv_path

    def process_acceleration_data(self):
        """Process acceleration sensor data from Resensys API (HPA-Z)"""
        print("Fetching acceleration sensor data from Resensys...")
        print(f"  Total sensors: {len(self.sensor_data)}")

        # Debug: show all sensor types
        for s in self.sensor_data:
            print(f"    - {s['code_name']}: type='{s['type']}'")

        accel_stats_list = []

        # Process acceleration sensors (type contains 'AC' or 'accel')
        for sensor in self.sensor_data:
            sensor_type = sensor['type'].lower()
            code_name = sensor['code_name'].lower()
            # Check if it's an acceleration sensor (case-insensitive)
            is_accel = 'accel' in sensor_type or '-ac-' in code_name
            print(f"  Checking {sensor['code_name']}: type={sensor_type}, code={code_name}, is_accel={is_accel}")
            if not is_accel:
                continue

            print(f"\nProcessing acceleration sensor {sensor['code_name']}...")

            # Fetch HPA-Z (acceleration Z-axis) data
            df_accel = self.fetch_sensor_data_from_resensys(
                sensor,
                measurement_type="HPA-Z",
                unit="mg"
            )

            if df_accel is not None and not df_accel.empty:
                # Calculate stats
                stats = self.calculate_stats(df_accel)
                if stats:
                    stats['sensor'] = sensor['code_name']
                    stats['site_id'] = sensor['site_id']
                    stats['device_id'] = sensor['device_id']
                    stats['data'] = df_accel
                    stats['type'] = 'acceleration'
                    accel_stats_list.append(stats)

                    # Create red acceleration chart
                    self.create_acceleration_chart(df_accel, sensor, stats)

        self.acceleration_stats_data = accel_stats_list
        print(f"\nProcessed {len(accel_stats_list)} acceleration sensors")

        return accel_stats_list

    @staticmethod
    def _span_date_formatter(span_seconds):
        """Tick-label function for a time axis spanning `span_seconds`:
        one consistent format per span, so short windows never mix
        seconds, minutes and dates on the same axis."""
        def _fmt(x, pos=None):
            dt = mdates.num2date(x)
            if span_seconds < 1:
                return dt.strftime("%H:%M:%S.%f")[:-3]
            elif span_seconds < 3600:
                return dt.strftime("%H:%M:%S")
            elif span_seconds < 86400:
                return dt.strftime("%H:%M")
            else:
                return dt.strftime("%m-%d\n%H:%M")
        return _fmt

    @staticmethod
    def _peak_index(values):
        """Index of the largest-magnitude sample (a negative excursion counts)."""
        return values.abs().idxmax()

    def create_acceleration_chart(self, df, sensor, stats):
        """Create acceleration chart with red color (section 1.1.2 style matching 1.2.2)"""
        from matplotlib.ticker import AutoMinorLocator, FuncFormatter, MaxNLocator

        fig, ax = plt.subplots(figsize=(12, 4), dpi=150)
        fig.patch.set_facecolor('white')
        ax.set_facecolor('white')

        sensor_name = sensor.get('code_name', '') or sensor.get('device_id', '')
        if not sensor_name:
            print(f"    ! Skipping chart: empty sensor name")
            plt.close(fig)
            return

        # Downsample if too many points (like section 1.2.2)
        if len(df) > 20000:
            df_plot = df.iloc[::5]
        else:
            df_plot = df

        # Scatter + line plot (like section 1.2.2)
        ax.scatter(
            df_plot['time'],
            df_plot['value'],
            s=4,
            marker='.',
            linewidths=0,
            alpha=0.9,
            color='red',
        )
        ax.plot(
            df_plot['time'],
            df_plot['value'],
            color='red',
            linewidth=0.4,
            alpha=0.6,
        )

        # No title - moved to caption. Timestamps are Europe/Athens local
        # (resensys_time.timestamps_to_site_local), not UTC.
        ax.set_xlabel('Time (Europe/Athens)', fontsize=18)
        ax.set_ylabel('HPA-Z (mg)', fontsize=18)
        ax.grid(True, which='both', axis='both', alpha=0.3)

        # Add frame (box) around the plot
        for spine in ax.spines.values():
            spine.set_linewidth(1.2)

        # Span-aware x-axis formatting
        t_min = pd.to_datetime(df_plot['time']).min()
        t_max = pd.to_datetime(df_plot['time']).max()
        span_seconds = max((t_max - t_min).total_seconds(), 1e-9)

        locator = mdates.AutoDateLocator(minticks=4, maxticks=8)
        ax.xaxis.set_major_locator(locator)
        ax.xaxis.set_major_formatter(FuncFormatter(self._span_date_formatter(span_seconds)))

        ax.yaxis.set_major_locator(MaxNLocator(nbins=8))
        ax.yaxis.set_minor_locator(AutoMinorLocator(2))
        ax.tick_params(axis='both', labelsize=14)

        # Peak annotation (largest magnitude, like section 1.2.2)
        if not df_plot['value'].isna().all():
            peak_idx = self._peak_index(df_plot['value'])
            t_peak = df_plot.loc[peak_idx, 'time']
            v_peak = df_plot.loc[peak_idx, 'value']
            ax.scatter([t_peak], [v_peak], color='black', s=20, zorder=5)
            ax.annotate(
                f'Peak: {v_peak:.1f} mg',
                xy=(t_peak, v_peak),
                xytext=(0, -20),
                textcoords='offset points',
                ha='center',
                fontsize=14,
                arrowprops=dict(arrowstyle='->', lw=0.8),
            )

        fig.autofmt_xdate(rotation=0, ha='center')
        fig.tight_layout()

        filename = self.output_dir / f"{sensor_name}_acceleration.png"
        fig.savefig(filename)
        plt.close(fig)

        print(f"    Saved acceleration chart: {filename.name}")

    def generate_acceleration_table(self):
        """Generate the statistics table for section 1.1.2 acceleration"""
        print("\n" + "="*100)
        print("1.1.2 Καταγραφές επιτάχυνσης")
        print("="*100)

        if not self.acceleration_stats_data:
            print("No acceleration sensor data available for table generation")
            return

        # Print table header
        print(f"{'Αισθητήρας':<20} {'Μέσος όρος (με)':<15} {'Ελάχιστη τιμή (με)':<18} {'Μέγιστη τιμή (με)':<18} {'Ημερήσια διακύμανση':<18}")
        print("-" * 100)

        # Print table rows
        for stat in self.acceleration_stats_data:
            sensor_name = stat['sensor']
            mean_val = stat['mean']
            min_val = stat['min']
            max_val = stat['max']
            daily_variation = stat['daily_variation']

            print(f"{sensor_name:<20} {mean_val:>14.2f} {min_val:>17.2f} {max_val:>17.2f} {daily_variation:>17.2f}")

        print("="*100)
        print()

    def save_acceleration_stats_csv(self):
        """Save acceleration stats to CSV in the output dir for later use in report tables."""
        print(f"  Saving acceleration CSV... data count: {len(self.acceleration_stats_data)}")
        if not self.acceleration_stats_data:
            print("  No acceleration data to save!")
            return
        rows = [
            {
                'Αισθητήρας': s['sensor'],
                'Μέσος όρος (mg)': round(s['mean'], 3),
                'Ελάχιστη τιμή (mg)': round(s['min'], 3),
                'Μέγιστη τιμή (mg)': round(s['max'], 3),
                'Ημερήσια διακύμανση': round(s['daily_variation'], 3),
            }
            for s in self.acceleration_stats_data
        ]
        df = pd.DataFrame(rows)
        # Use safe filename for CSV to match folder naming
        safe_name = re.sub(r"[^a-zA-Z0-9_\-.]+", "_", self.bridge_name)
        csv_path = self.output_dir / f"{safe_name}_acceleration_stats.csv"
        df.to_csv(csv_path, index=False, encoding='utf-8-sig')
        print(f"    Saved acceleration stats CSV: {csv_path}")
        return csv_path

    def generate_report(self):
        """Generate the complete section 1.1.1 report"""
        print("Generating Section 1.1.1 - Καταγραφές παραμόρφωσης")
        print("="*60)

        # Step 1: Fetch sensor information from API
        sensors = self.fetch_sensor_info()
        if not sensors:
            print("No sensors found. Exiting.")
            return

        # Step 2: Login to Resensys
        try:
            self.login_resensys()
        except Exception as e:
            print(f"Resensys login failed: {e}")
            return

        # Step 3: Process sensor data from Resensys (fetches data + creates charts)
        stats = self.process_sensor_data()
        if not stats:
            print("No sensor statistics generated. Exiting.")
            return

        # Step 4: Generate table
        self.generate_table()

        # Step 5: Save stats CSV
        self.save_stats_csv()

        # Step 6: Process acceleration sensor data (section 1.1.2)
        # NOTE: Acceleration data is now fetched by accel_fetcher.py
        # print("\n" + "="*60)
        # accel_stats = self.process_acceleration_data()
        # Step 7: Generate acceleration table
        # self.generate_acceleration_table()

        # Step 8: Save acceleration stats CSV
        self.save_acceleration_stats_csv()

        # Step 9: Show chart locations
        self.show_chart_locations()

        print(f"\n[OK] Section 1.1.1 report complete!")
        print(f"  - Processed {len(stats)} strain gauge sensors")
        # print(f"  - Processed {len(accel_stats)} acceleration sensors")
        print(f"  - Charts saved to: {self.output_dir}/")
        print(f"  - Date range: {self.date_config['Pilot_Date_Start']} to {self.date_config['Pilot_Date_Finish']}")


def main():
    """Main function to run the deformation report section"""
    report = DeformationReportSection()
    report.generate_report()


if __name__ == "__main__":
    main()
