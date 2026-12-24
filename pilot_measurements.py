"""Use the demo's read-only measurement reader for a pilot report."""

import importlib.util
import os
import re
import threading
from copy import deepcopy
from datetime import datetime, timedelta
from functools import lru_cache
from pathlib import Path

import pandas as pd
from dotenv import dotenv_values


DEMO_ROOT = Path("/data-fast/resensys-bridges-demo-db")
_active_database = None
_database_lock = threading.Lock()

# Data Explorer uses this divisor for the default All Points view. Start at
# the first reading, just as the portal's plotting loop does.
PORTAL_POINTS_PER_SERIES = 4096
PILOT_DATE_OVERRIDES = {
    "ΚΜΑ_026_ΣΙΔ": ("2026-01-29", "2026-03-29"),
}


def pilot_dated_metadata(code_name, data):
    """Apply corrections scoped to pilot reports."""
    dates = PILOT_DATE_OVERRIDES.get(code_name)
    if not dates or not data:
        return data
    data = deepcopy(data)
    for region in data.get("regions", []):
        for bridge in region.get("bridges", []):
            for site in bridge.get("sites", []):
                for sensor in site.get("sensors", []):
                    sensor["Pilot_Date_Start"], sensor["Pilot_Date_Finish"] = dates
    return data


def portal_plot_points(frame, value_column, precision=None):
    stride = max(1, len(frame) // PORTAL_POINTS_PER_SERIES)
    points = frame.iloc[::stride].copy()
    if precision is not None and precision >= 0:
        points[value_column] = points[value_column].map(
            lambda value: round(float(value), precision)
        )
    return points


def active_database():
    return _active_database


def is_water_level(sensor):
    kind = (sensor.get("type") or "").strip().lower()
    return kind in ("waterlevel", "water level", "water sensor", "wls")


def is_gateway(sensor):
    kind = (sensor.get("type") or "").strip().lower()
    return kind in ("gateway", "gateaway", "gw", "snmx", "snmx gateway")


def measurement_source():
    source = os.environ.get("PILOT_MEASUREMENT_SOURCE", "db")
    if source not in ("api", "db"):
        raise ValueError("PILOT_MEASUREMENT_SOURCE must be api or db")
    return source


def add_source_argument(parser):
    parser.add_argument("--measurement-source", choices=("api", "db"),
                        default=measurement_source(),
                        help="Sensor data from the read-only database (default) or Resensys API")


@lru_cache(maxsize=1)
def demo_reader():
    path = Path(os.environ.get(
        "PILOT_DB_ADAPTER", DEMO_ROOT / "service" / "direct_measurements.py"))
    spec = importlib.util.spec_from_file_location("pilot_demo_direct_measurements", path)
    if spec is None or spec.loader is None or not path.is_file():
        raise RuntimeError("The demo direct measurement adapter is unavailable")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.DirectMeasurements


def configure_database():
    fields = ("DEMO_DB_HOST", "DEMO_DB_USER", "DEMO_DB_PASSWORD")
    if any(not os.environ.get(field) for field in fields):
        config = Path(os.environ.get("PILOT_DB_ENV_FILE", DEMO_ROOT / "worker.env"))
        values = dotenv_values(config)
        if config == DEMO_ROOT / "worker.env" and not values.get("DEMO_DB_HOST"):
            unit = DEMO_ROOT / "resensys-bridges-demo-db-worker.service"
            for line in unit.read_text(encoding="utf-8").splitlines() if unit.is_file() else ():
                if line.startswith("Environment=DEMO_DB_HOST="):
                    values["DEMO_DB_HOST"] = line.split("=", 2)[2].strip().strip('"')
                    break
        for field in fields:
            if values.get(field):
                os.environ.setdefault(field, values[field])
    missing = [field for field in fields if not os.environ.get(field)]
    if missing:
        raise RuntimeError("Missing database configuration: " + ", ".join(missing))


class PilotDatabase:
    def __init__(self, metadata, run_dir):
        configure_database()
        self.reader = demo_reader()(metadata, run_dir)
        self.cache_directory = Path(run_dir) / "measurement-cache"
        try:
            # Keep metadata identities and allow stations verified by the DB
            # registration for the same device, including historical moves.
            for did, sid, *_ in self.reader.registration:
                did, sid = str(did).strip(), str(sid).strip()
                if did in self.reader.verified_stations and re.fullmatch(r"[0-9A-Fa-f]{2}-[0-9A-Fa-f]{2}", sid):
                    self.reader.verified_stations[did].add(sid)
        except Exception as error:
            if self.reader.db is not None:
                self.reader.db.close()
            raise RuntimeError(f"Pilot database registration failed ({type(error).__name__})") from None

    def __enter__(self):
        global _active_database
        _database_lock.acquire()
        _active_database = self
        return self.acquire

    def __exit__(self, *_exc):
        global _active_database
        try:
            if self.reader.db is not None:
                self.reader.db.close()
        finally:
            _active_database = None
            _database_lock.release()

    def acquire(self, payload):
        """Return the record shape expected by the pilot chart code."""
        try:
            data, _seconds, _missing_table = self.reader.measurements(payload)
        except Exception as error:
            context = ", ".join(f"{key}={payload[key]}" for key in ("SID", "DID", "DF"))
            errno = getattr(error, "errno", None)
            code = f", error {errno}" if isinstance(errno, int) else ""
            raise RuntimeError(f"Pilot database read failed ({context}, {type(error).__name__}{code})") from None
        if data.empty:
            return {}
        return data.reset_index(drop=True).to_dict("index")

    def plot_precision(self, sid, did, df):
        if sid not in self.reader.verified_stations.get(did, ()):
            raise ValueError("Device and station are outside this report")
        rows = self.reader.select(
            "SELECT NUMPRECISION FROM rs_bridges_stage_reginfo.registration "
            "WHERE SID=%s AND DID=%s AND DATAFORMAT=%s LIMIT 1",
            (sid, did, df),
        )
        return int(rows[0][0]) if rows and rows[0][0] is not None else None

    def _read_samples(self, sid, did, df, start, end, *, latest=False):
        # Use the demo's verified channel and calibration, but read the
        # original UTC timestamp instead of its API-compatible wall time.
        if (sid not in self.reader.verified_stations.get(did, ())
                or not re.fullmatch(r"[0-9A-Fa-f]{2}-[0-9A-Fa-f]{2}", sid)
                or not re.fullmatch(r"[0-9A-Fa-f]{2}(?:-[0-9A-Fa-f]{2}){2,5}", did)):
            raise ValueError("Device and station are outside this report")
        try:
            channel = self.reader.channel(did, sid, df)
            if channel is None:
                return []
            _, _, coefficient, offset = channel
            if coefficient is None or offset is None:
                raise ValueError("Missing channel calibration")
            station = sid.replace("-", "")
            table = f"`Data_{station}`.`Data.{did.replace('-', '')}.{station}.{df}`"
            sample_time = ("TIMESTAMPADD(MICROSECOND, -1000 * Optional, Time)"
                           if df in (32000, 33000, 35004) else "Time")
            order = "DESC LIMIT 1" if latest else "ASC"
            try:
                return self.reader.select(
                    f"SELECT {sample_time} AS sample_time, %s * (Value - %s) FROM {table} "
                    "WHERE Time >= %s AND Time <= %s AND Value IS NOT NULL "
                    "HAVING sample_time >= %s AND sample_time < %s "
                    f"ORDER BY sample_time {order}",
                    (coefficient, offset, start, end, start, end),
                )
            except Exception as error:
                if getattr(error, "errno", None) == 1146:
                    return []
                raise
        except Exception as error:
            raise RuntimeError(
                f"Pilot database historical read failed (SID={sid}, DID={did}, DF={df}, "
                f"{type(error).__name__})"
            ) from None

    def water_level_samples(self, sensor):
        """Calibrated Distance_Avr-S display points over the pilot dates."""
        sid, did = sensor.get("site_id"), sensor.get("device_id")
        if not sid or not did or (sensor.get("sensor_status") or "").strip().upper() == "NO DATA":
            return []
        from resensys_v3 import fetch_data_v3

        start = datetime.fromisoformat(sensor["Pilot_Date_Start"])
        end = datetime.fromisoformat(sensor["Pilot_Date_Finish"]).replace(hour=23, minute=59, second=59)
        frame = fetch_data_v3(sid, did, "35004", start, end)
        if frame is None or frame.empty:
            return []
        points = portal_plot_points(frame, "value", self.plot_precision(sid, did, 35004))
        return list(zip(pd.to_datetime(points["timestamp"], utc=True), points["value"]))

    def status_tables(self, sensors, pilot_finish):
        """Measurements for pilot status tables on the final UTC pilot day."""
        start = datetime.strptime(pilot_finish.split()[0].split("T")[0], "%Y-%m-%d")
        end = start + timedelta(days=1)
        results = {name: {} for name in ("battery", "strain", "hpa", "charge", "wls")}
        for sensor in sensors:
            did, sid = sensor.get("device_id"), sensor.get("site_id")
            if not did:
                continue
            kind = (sensor.get("type") or "").lower()
            extra = {}
            if "strain" in kind:
                extra["strain"] = ("Strain", "Παραμόρφωση", (32000,))
            if kind in ("accelerometer", "accel", "vibration"):
                extra["hpa"] = ("HPA", "Επιτάχυνση HPA-Z (mg)", (33000,))
            if is_gateway(sensor):
                extra["charge"] = ("Charge", "Ρεύμα φόρτισης (mA)", (22006, 22007))
            if is_water_level(sensor):
                extra["wls"] = ("Water Level", "Απόσταση Distance_Avr-S (mm)", (35004,))
            if not sid:
                unavailable = {"fetch_ok": False, "error": "Δεν υπάρχει κωδικός σταθμού."}
                for name in ("battery", *extra):
                    results[name][did] = unavailable
                continue
            battery = (self._read_samples(sid, did, 22002, start, end, latest=True)
                       or self._read_samples(sid, did, 3003, start, end, latest=True))
            results["battery"][did] = self._status_result(
                battery[0] if battery else None, "Battery Voltage",
                "Ιστορική τάση μπαταρίας από τη βάση. Δεν αξιολογήθηκε.")
            for name, (metric, description, formats) in extra.items():
                readings = []
                if (sensor.get("sensor_status") or "").strip().upper() != "NO DATA":
                    for df in formats:
                        readings.extend((row, df) for row in self._read_samples(
                            sid, did, df, start, end, latest=True))
                sample, df = max(readings, key=lambda item: item[0][0], default=(None, None))
                if name == "charge" and df is not None:
                    description += f", κανάλι {df - 22005}"
                results[name][did] = self._status_result(
                    sample, metric, f"{description} από τη βάση. Δεν αξιολογήθηκε.")
        return results

    @staticmethod
    def _status_result(sample, metric, reason):
        if sample is None:
            return {"fetch_ok": True, "verdict": None,
                    "reason": "Δεν βρέθηκε μέτρηση την τελευταία ημέρα της πιλοτικής (UTC)."}
        stamp, value = sample
        return {"fetch_ok": True, "verdict": None, "metrics": {metric: f"{value:.3f}"},
                "latest_time": stamp.strftime("%d/%m/%Y %H:%M:%S"), "reason": reason}
