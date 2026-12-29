"""
Bridge report generator.

Reads bridge code_names from an Excel file or a .txt list, fetches info
via bridge_info module, and produces .docx reports by replacing {TAG}
placeholders in a template .docx.

Usage:
    python main.py --bridges bridges.txt --template template.docx
    python main.py --excel bridges.xlsx --template template.docx --out output
"""

from __future__ import annotations

import os as _bc_os
import sys as _bc_sys
_BC_DIR = _bc_os.path.normpath(_bc_os.path.join(_bc_os.path.dirname(_bc_os.path.abspath(__file__)), "bridge_common"))
if _BC_DIR not in _bc_sys.path:  # shared modules: see bridge_common/README.md
    _bc_sys.path.insert(0, _BC_DIR)
import argparse

import cover_page
# Πλαίσιο ερμηνείας + Συντελεστές, sections 1 and 2. Shared byte-for-byte
# with the Bimonthly, TER and Monthly report projects -- see the docstring
# in report_preamble.py.
import report_preamble
import copy
import io
import json
import os
import re
import shutil
from pathlib import Path
from tempfile import mkdtemp
from typing import Any, BinaryIO, Dict, Iterable

import requests
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Inches, Pt, RGBColor
import docx.opc.constants
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from openpyxl import load_workbook
import pandas as pd

from bridge_info import (
    build_tag_map,
    clamp_window,
    fetch_bridge,
    fetch_site_ids,
    installation_date,
    resensys_login,
)

from sensor_data import process_all_sensor_data
from report_batch import run_with_deferral, download_failures, gave_up_count, save_docx_atomically
import report_stamp                    # which code produced the report (docx properties)
import docx_pictures                  # pictures python-docx refuses, re-encoded (bridge_common)
from battery_checker import check_battery
from signal_checker import check_signal
from strain_checker import check_strain
from hpa_checker import check_hpa
from charge_checker import check_charge
from wls_checker import check_wls
from wls_raw_charts import generate_wls_charts
from data_consumption import get_site_data_consumption
import api_bytes_tracker
from influence_lines import InfluenceLine, stage_onedrive_influence_lines
from pilot_measurements import (
    PilotDatabase, add_source_argument, is_gateway, measurement_source, pilot_dated_metadata,
)
from report_api import api_cache_directory
from resensys_hosts import API_ROOT

PLACEHOLDER_RE = re.compile(r"\{([A-Z0-9_]+)\}")

PILOT_REPORTS_DIR = Path(os.getenv("PILOT_REPORTS_DIR") or Path(__file__).resolve().parent / "generated_reports")
REPORT_GRAPH_ROOT = api_cache_directory(Path("graphs"), API_ROOT)


def _copy_to_pilot_reports_dir(path: Path, subdir: str = "") -> None:
    """Copy a finished report into PILOT_REPORTS_DIR (the shared folder on
    the Windows machine these are issued from). Skipped where that path is
    not an absolute one: on macOS/Linux "C:/..." is a relative path, and
    the copy created a literal "C:" folder inside the project on every run."""
    if not PILOT_REPORTS_DIR.is_absolute():
        return
    dest = PILOT_REPORTS_DIR / subdir if subdir else PILOT_REPORTS_DIR
    dest.mkdir(parents=True, exist_ok=True)
    shutil.copy2(str(path), str(dest / path.name))

ELLADA2_LOGO_PATH = Path(__file__).parent / "ellada2" / "Greece 2.0_NextGeneration_gr 1.png"


def add_ellada2_logo(doc, width=Cm(8.9)) -> None:
    """Append the Ellada 2.0 / NextGenerationEU logo as a centered paragraph."""
    if not ELLADA2_LOGO_PATH.exists():
        print(f"  ! Ellada 2.0 logo file not found: {ELLADA2_LOGO_PATH}")
        return
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    docx_pictures.add_picture(para.add_run(), ELLADA2_LOGO_PATH, width=width)


def _strip_trailing_logo(source) -> None:
    """Remove the trailing Ellada 2.0 logo paragraph (image only, no text) from a doc."""
    body = source.element.body
    for child in reversed(body):
        tag = child.tag.split("}")[-1]
        if tag != "p":
            continue
        texts = "".join(t.text or "" for t in child.iter(qn("w:t"))).strip()
        npic = child.xml.count("<pic:pic")
        if npic and not texts:
            body.remove(child)
        return


def _strip_trailing_page_breaks(source) -> int:
    """Remove the page-break-only paragraphs a document ends with.

    Every section of a bridge chapter ends with a page break, the last one
    included. Whoever appends the chapter to a region or combined report adds
    the break before the next chapter itself, so the chapter's own closing
    break made two in a row: one blank page after every bridge. Paragraphs
    with text, a picture or anything but a page break are left alone, and so
    is the empty paragraph that keeps a closing table rendered.
    Returns the number of paragraphs removed.
    """
    body = source.element.body
    removed = 0
    for child in list(reversed(body)):
        tag = child.tag.split("}")[-1]
        if tag == "sectPr":
            continue
        if tag != "p":
            break
        breaks = [b for b in child.iter(qn("w:br")) if b.get(qn("w:type")) == "page"]
        texts = "".join(t.text or "" for t in child.iter(qn("w:t"))).strip()
        has_object = any(True for _ in child.iter(qn("w:drawing"))) or \
            any(True for _ in child.iter(qn("w:pict")))
        if not breaks or texts or has_object:
            break
        body.remove(child)
        removed += 1
    return removed


def _add_pilot_period_paragraph(doc, pilot_start: str, pilot_finish: str) -> None:
    """State the period of the Pilot Operation on its own, ahead of the
    measurements. It used to appear only inside the data-consumption sentence
    of section x.4.1, where a reader looking for the period did not find it."""
    if not (pilot_start and pilot_finish):
        return
    p = doc.add_paragraph(
        f"Η περίοδος της Πιλοτικής Λειτουργίας της γέφυρας, στην οποία αναφέρονται οι "
        f"μετρήσεις που ακολουθούν, είναι από {_format_date_el(pilot_start)} έως "
        f"{_format_date_el(pilot_finish)} (UTC)."
    )
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for run in p.runs:
        run.font.size = Pt(11)
        run.font.name = "Arial"


def _format_date_el(date_str: str) -> str:
    """Convert YYYY-MM-DD[ HH:MM:SS] to DD/MM/YYYY[ HH:MM:SS]."""
    if not date_str:
        return ""
    try:
        from datetime import datetime
        if " " in date_str and len(date_str) >= 16:
            dt = datetime.strptime(date_str[:19], "%Y-%m-%d %H:%M:%S")
            return dt.strftime("%d/%m/%Y %H:%M:%S")
        dt = datetime.strptime(date_str[:10], "%Y-%m-%d")
        return dt.strftime("%d/%m/%Y")
    except (ValueError, IndexError):
        return date_str


def _sanitize_xml(value: str) -> str:
    """Remove NULL bytes and control characters that break XML parsing."""
    if not value:
        return ""
    import unicodedata
    return "".join(c for c in value if unicodedata.category(c)[0] != "C" or c in "\t\n\r")


# ---------------------------------------------------------------------------
# Cache for bridge data to avoid redundant API calls
# ---------------------------------------------------------------------------
import threading

_cache_lock = threading.Lock()
_bridge_data_cache: dict[str, dict] = {}


# ---------------------------------------------------------------------------
# Utility: parallelized checker batch execution
# ---------------------------------------------------------------------------
def _cached_fetch_bridge(code_name: str) -> dict:
    """Fetch bridge data with thread-safe in-memory cache. Returns {} on failure."""
    with _cache_lock:
        if code_name in _bridge_data_cache:
            return _bridge_data_cache[code_name]
    try:
        data = fetch_bridge(code_name)
    except Exception as exc:
        print(f"     ! fetch_bridge failed: {exc}")
        data = {}
    with _cache_lock:
        _bridge_data_cache[code_name] = data
    return data


_FETCH_FAILED_TEXT = {
    "strain": "Τα δεδομένα παραμόρφωσης δεν ήταν διαθέσιμα κατά τη σύνταξη της αναφοράς: "
              "η λήψη τους από τον διακομιστή απέτυχε. Η ενότητα δεν έχει συμπληρωθεί.",
    "temperature": "Τα δεδομένα θερμοκρασίας δεν ήταν διαθέσιμα κατά τη σύνταξη της αναφοράς: "
                   "η λήψη τους από τον διακομιστή απέτυχε. Η ενότητα δεν έχει συμπληρωθεί.",
    "accel": "Τα δεδομένα επιτάχυνσης δεν ήταν διαθέσιμα κατά τη σύνταξη της αναφοράς: "
             "η λήψη τους από τον διακομιστή απέτυχε. Η ενότητα δεν έχει συμπληρωθεί.",
}


def _missing_data_text(no_data_text: str, kind: str, fetch_failed) -> str:
    """What an empty section says. "No data" and "the fetch failed" are
    different findings and read differently: the first is about the
    bridge, the second about the run that produced the report."""
    return _FETCH_FAILED_TEXT[kind] if fetch_failed else no_data_text


def _fetch_failed_note(fetch_failed) -> str:
    """Sentence under a table that is missing sensors because their fetch
    failed ('' when none did, or when all did and the table is absent)."""
    names = [shorten_sensor_name(str(n)) for n in (fetch_failed or []) if n != "*"]
    if not names:
        return ""
    return ("Σημείωση: η λήψη δεδομένων από τον διακομιστή απέτυχε για "
            f"{len(names)} αισθητήρ{'α' if len(names) == 1 else 'ες'} "
            f"({', '.join(names)}), που δεν περιλαμβάν{'εται' if len(names) == 1 else 'ονται'} στον πίνακα.")


def _checked_bad(result: dict) -> bool:
    """True when the status check ran and the server judged the reading BAD,
    as opposed to the check failing. check_status() answers a bad verdict
    with {ok: False, raw, latest_time, explain, metrics} and a failure with
    {ok: False, error | status_code}. The tables used to print a bad reading
    as "—  N/A  Ο έλεγχος δεν ολοκληρώθηκε", so a weak battery looked like a
    server error and its voltage was lost (Globiled review, 03/11/2026)."""
    r = result or {}
    # Since 08/12/2026 a result carries "verdict" (True/False/None); only an
    # explicit False is a bad reading. None -- the server gave no verdict,
    # e.g. "no_data" for a device with no recent reading -- is N/A with the
    # server's reason (_checked_unknown). A result without the key is read
    # the old way.
    return ((not r.get("ok")) and "metrics" in r and not r.get("error")
            and not r.get("status_code") and r.get("verdict", False) is False)


def _checked_unknown(result: dict) -> bool:
    """True when the check ran but the server gave no verdict (status
    "no_data" and the like): the row shows the value and time if any,
    «N/A» and the reason, never «ΑΔΥΝΑΜΗ»/«Κακή» (Globiled's three-state
    status check of 03/11/2026, ported 08/12/2026)."""
    r = result or {}
    return ("verdict" in r and r["verdict"] is None and "metrics" in r
            and not r.get("error") and not r.get("status_code"))


def _explain_words(result: dict) -> str:
    """The checker's sentence reduced to its capitalised verdict words
    ("ΚΑΛΗ", "ΑΔΥΝΑΜΗ"), or the whole sentence when it has none."""
    explain = (result or {}).get("explain", "")
    words = re.findall(r'\b[Α-ΩΆΈΉΊΌΎΏΪΫ]{2,}\b', explain)
    return " ".join(words) if words else explain


def _check_failure_text(result: dict) -> str:
    """The reason a status check gave no verdict, in words for the report.
    The raw upstream text ("HTTP 500", a urllib3 exception) used to go
    straight into the table."""
    err = str((result or {}).get("error") or "")
    low = err.lower()
    if "staging" in low:
        return "Ο έλεγχος δεν διατίθεται στο δοκιμαστικό API (staging)"
    if "api_key" in low:
        return "Ο έλεγχος δεν εκτελέστηκε: δεν έχει οριστεί κλειδί πρόσβασης στον διακομιστή"
    if "timed out" in low or "timeout" in low:
        return "Ο διακομιστής δεν απάντησε εγκαίρως· ο έλεγχος δεν ολοκληρώθηκε"
    if low.startswith("upstream error"):
        return "Δεν ήταν δυνατή η επικοινωνία με τον διακομιστή· ο έλεγχος δεν ολοκληρώθηκε"
    if low.startswith("invalid response"):
        return "Ο διακομιστής δεν έδωσε έγκυρη απάντηση· ο έλεγχος δεν ολοκληρώθηκε"
    if (result or {}).get("status_code") or low.startswith("http"):
        # Mostly the battery check answering HTTP 503 after every retry
        # (16/12/2026: 122 rows). Neutral words, the user's choice of 24/12.
        return "Μη διαθέσιμη κατά τη σύνταξη της αναφοράς"
    return "Ο έλεγχος δεν ολοκληρώθηκε· η κατάσταση δεν είναι διαθέσιμη"


def _format_measurement_time(value) -> str:
    """The time a reading was actually taken, as DD/MM/YYYY HH:MM, or "—"
    when there is none. The status tables used to print the last day of
    the period at 14:00 on every row, whatever the reading's own time."""
    text = str(value or "").strip()
    if not text:
        return "—"
    if not re.match(r"\d{4}-\d{2}-\d{2}", text):
        return text  # not ISO-like: print as given rather than guess day/month
    try:
        return pd.to_datetime(text).strftime("%d/%m/%Y %H:%M")
    except (ValueError, TypeError):
        return text


_TOP_STRAIN_SENSORS = 4
# A gauge whose readings span more than this over the period is not chosen
# for the charts in the main text: such a span is a fault of the gauge or of
# its record, not the response of a bridge in service (16/12/2026: 75 005 με
# on ΘΕΣ_015, 57 239 με on ΑΤΤ_009), and "the four with the largest
# variation" picked exactly those. Its table row is unchanged. The user's
# decision of 24/12/2026.
_STRAIN_CHART_MAX_RANGE = 2000.0


def _strain_selection(stats_csv) -> tuple[set, int]:
    """(sensors whose charts go in the main text, number of sensors with data).

    The _TOP_STRAIN_SENSORS with the largest variation over the period,
    |max - min| in με. Ranking by the largest absolute reading, as before,
    ranked the gauges by their zero offset (several hundred με) rather
    than by how much they responded."""
    if not (stats_csv and Path(stats_csv).exists()):
        return set(), 0
    try:
        df = pd.read_csv(stats_csv, encoding="utf-8-sig")
        min_col, max_col = "Ελάχιστη τιμή (με)", "Μέγιστη τιμή (με)"
        if min_col not in df.columns or max_col not in df.columns:
            return set(), len(df)

        df["_variation"] = (df[max_col].astype(float) - df[min_col].astype(float)).abs()
        plausible = df[df["_variation"] <= _STRAIN_CHART_MAX_RANGE]
        if len(plausible) < len(df):
            print(f"  strain charts: {len(df) - len(plausible)} gauge(s) with a span above "
                  f"{_STRAIN_CHART_MAX_RANGE:.0f} με left out of the selection")
        # With no gauge under the limit the old choice stands, so the section
        # still has its charts.
        ranked = plausible if not plausible.empty else df
        top = ranked.sort_values("_variation", ascending=False).head(_TOP_STRAIN_SENSORS)
        return set(top["Αισθητήρας"].str.replace("_strain", "", regex=False)), len(df)
    except Exception as exc:
        print(f"  ! top sensor selection failed: {exc}")
        return set(), 0


def _strain_selection_sentence(n_sensors: int) -> str:
    """Which sensors' charts follow the summary table, by how many have data."""
    if n_sensors > _TOP_STRAIN_SENSORS:
        return (f" Στη συνέχεια, από τους {n_sensors} αισθητήρες παρουσιάζονται ενδεικτικά "
                "οι τέσσερις με τη μεγαλύτερη διακύμανση.")
    if n_sensors > 1:
        return f" Στη συνέχεια παρουσιάζονται οι καταγραφές και των {n_sensors} αισθητήρων."
    if n_sensors == 1:
        return " Στη συνέχεια παρουσιάζεται η καταγραφή του αισθητήρα."
    return ""


def _is_water_level_sensor(sensor: dict) -> bool:
    """A water-level sensor, by type or by code name. The type alone is not
    enough: the bridge API calls these "Water Sensor", and every check here
    asked for "waterlevel", so a WL-nn sensor was listed in the battery
    table while the report said the bridge had no water-level sensors."""
    stype = re.sub(r"[\s_-]+", "", (sensor.get("type") or "").lower())
    if stype in ("waterlevel", "watersensor", "wls", "wl"):
        return True
    name = (sensor.get("Code_name") or sensor.get("code_name") or "").upper()
    return re.search(r"(^|-)WLS?-?\d", name) is not None


def _batch_check_sensors(sensors: list, check_fn, precomputed: dict | None = None) -> dict:
    """Execute check_fn(device_id) in parallel for all sensors.

    If precomputed is provided, use it instead of calling the check function.
    Returns a dict mapping device_id -> check result dict.
    """
    if precomputed is not None:
        return precomputed
    from concurrent.futures import ThreadPoolExecutor, as_completed
    results: dict = {}
    valid_sensors = [(s.get("device_id", ""), s) for s in sensors if s.get("device_id")]
    if not valid_sensors:
        return results
    with ThreadPoolExecutor(max_workers=10) as ex:
        futures = {ex.submit(check_fn, did): did for did, _ in valid_sensors}
        for f in as_completed(futures):
            did = futures[f]
            try:
                results[did] = f.result()
            except Exception:
                results[did] = {"ok": False, "error": "check failed"}
    return results


def _run_all_checkers(sensors: list, skip: tuple[str, ...] = ()) -> dict[str, dict]:
    """Run battery, strain, hpa, charge, and wls checkers in parallel.

    `skip` names checkers whose results the report will not use: the strain
    and HPA tables show the 14:00 values when the series gave any. Running
    them anyway cost requests, and a server failure in one of them withheld
    the report (a give-up counts as missing data).

    Returns dict keyed by checker name, each value is a {did: result} mapping.
    """
    from concurrent.futures import ThreadPoolExecutor, as_completed
    strain_sensors = [s for s in sensors if "strain" in (s.get("type") or "").lower()] if sensors else []
    accel_only = [s for s in sensors if (s.get("type") or "").lower() in ("accelerometer", "accel", "vibration")] if sensors else []
    gw_sensors = [s for s in sensors if is_gateway(s)] if sensors else []
    wl_sensors = [s for s in sensors if _is_water_level_sensor(s)] if sensors else []

    results: dict[str, dict] = {}
    with ThreadPoolExecutor(max_workers=5) as ex:
        jobs = {"battery": (sensors, check_battery), "strain": (strain_sensors, check_strain),
                "hpa": (accel_only, check_hpa), "charge": (gw_sensors, check_charge),
                "wls": (wl_sensors, check_wls)}
        futures = {ex.submit(_batch_check_sensors, group, fn): key
                   for key, (group, fn) in jobs.items() if key not in skip}
        for f in as_completed(futures):
            key = futures[f]
            try:
                results[key] = f.result()
            except Exception:
                results[key] = {}
    return results


def _set_doc_font(doc, font_name: str = "Arial") -> None:
    """Force the report font everywhere a run can inherit one from.

    Word resolves a run's font through three layers, and a *Theme attribute at
    any layer overrides an explicit name beneath it -- so all three are fixed:

    1. docDefaults. The templates' rPrDefault says hAnsiTheme=minorHAnsi, so a
       run with no style and no direct font took the theme font (Aptos in the
       bridge template, Calibri in the region one) rather than Arial.
    2. Every style that still carries a *Theme font attribute -- not only
       Normal and Heading 1-9. Title, Subtitle and the "Heading N Char"
       character styles kept majorHAnsi, so Greek in a title, or in a run
       tagged with a heading character style, rendered in the theme font; on a
       machine without Aptos (older Office on the Windows box this pipeline
       also runs on) Word then substitutes something else again.
    3. Normal and Heading 1-9 get explicit names as before, plus the 12 pt
       heading size and the Heading 5 emphasis.

    hAnsi is the slot that governs Greek; all four slots are set anyway so
    Latin, Greek, complex-script and East-Asian runs agree.
    """
    from docx.oxml.ns import qn as _qn
    from docx.oxml import OxmlElement as _OxmlElement

    theme_attrs = ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme")
    name_attrs = ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia")

    def force(rPr) -> None:
        rFonts = rPr.find(_qn("w:rFonts"))
        if rFonts is None:
            rFonts = _OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in name_attrs:
            rFonts.set(_qn(attr), font_name)
        for attr in theme_attrs:
            if rFonts.get(_qn(attr)) is not None:
                del rFonts.attrib[_qn(attr)]

    styles_el = doc.styles.element

    # 1. docDefaults
    defaults = styles_el.find(_qn("w:docDefaults"))
    rpr_default = defaults.find(_qn("w:rPrDefault")) if defaults is not None else None
    if rpr_default is not None:
        rPr = rpr_default.find(_qn("w:rPr"))
        if rPr is None:
            rPr = _OxmlElement("w:rPr")
            rpr_default.append(rPr)
        force(rPr)

    # 2. any style still pointing at a theme font
    for style_el in styles_el.findall(_qn("w:style")):
        rPr = style_el.find(_qn("w:rPr"))
        rFonts = rPr.find(_qn("w:rFonts")) if rPr is not None else None
        if rFonts is not None and any(rFonts.get(_qn(a)) is not None for a in theme_attrs):
            force(rPr)

    # 3. the body and heading styles
    style_names = ["Normal"] + [f"Heading {i}" for i in range(1, 10)]
    for style_name in style_names:
        try:
            style = doc.styles[style_name]
        except KeyError:
            continue
        rPr = style.element.get_or_add_rPr()
        force(rPr)
        # Force 12pt on heading styles so they match body text
        if style_name.startswith("Heading"):
            for sz_tag in ("w:sz", "w:szCs"):
                el = rPr.find(_qn(sz_tag))
                if el is None:
                    el = _OxmlElement(sz_tag)
                    rPr.append(el)
                el.set(_qn("w:val"), "24")  # 24 half-points = 12pt
        if style_name == "Heading 5":
            style.font.bold = True
            style.font.color.rgb = RGBColor(0, 0, 0)
            style.paragraph_format.space_before = Pt(12)



def shorten_sensor_name(name: str) -> str:
    """Remove first two parts of sensor name (e.g., 'ATT-ATHA-AC-01' -> 'AC-01')."""
    if not name:
        return name
    parts = name.split("-")
    if len(parts) > 2:
        return "-".join(parts[2:])
    return name


class Counter:
    """Simple counter for sequential table and figure numbering."""
    def __init__(self):
        self.table_num = 1  # Start at 1 so first table is 2 (template has Table 1)
        self.figure_num = 0
        self.status_section = 1  # x.4.1 is the data-consumption subsection

    def next_table(self) -> int:
        self.table_num += 1
        return self.table_num

    def next_figure(self) -> int:
        self.figure_num += 1
        return self.figure_num

    def next_status_section(self) -> int:
        """Number of the next x.4.N subsection. x.4.1 (data consumption) is
        fixed; the status tables after it are numbered as they are written,
        so a disabled or skipped table leaves no gap."""
        self.status_section += 1
        return self.status_section


def _next_figure_number(counter, previous: int) -> int:
    """Number for the figure about to be captioned. Taken per figure, not
    per section: a section that claimed one number and counted on locally
    restarted the next section inside its own range (duplicate Σχήμα N)."""
    return counter.next_figure() if counter else previous + 1





# ---------------------------------------------------------------------------
# Excel input
# ---------------------------------------------------------------------------
def read_code_names(xlsx_path: Path, column: str | int = 1, sheet: str | None = None,
                    skip_header: bool = True) -> list[str]:
    """Read code_name values from a single column of an .xlsx file.

    `column` may be a 1-based int or a column letter (e.g. 'A').
    """
    wb = load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.active

    if isinstance(column, str) and not column.isdigit():
        col_idx = ws[f"{column}1"].column
    else:
        col_idx = int(column)

    values: list[str] = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if skip_header and i == 0:
            continue
        if col_idx - 1 >= len(row):
            continue
        cell = row[col_idx - 1]
        if cell is None:
            continue
        text = str(cell).strip()
        if text:
            values.append(text)
    return values


# ---------------------------------------------------------------------------
# DOCX placeholder replacement
# ---------------------------------------------------------------------------
def _replace_in_paragraph(paragraph, tags: Dict[str, str]) -> None:
    """Replace {TAG} tokens in a paragraph.

    Merges all run text first (handles placeholders split across runs),
    then writes back to the first run and clears the rest.
    Also applies XML-level replacement to catch any remaining splits.
    """
    # Pass 1: merge runs and replace
    full_text = "".join(run.text for run in paragraph.runs)
    if "{" in full_text:
        def repl(match: re.Match) -> str:
            return tags.get(match.group(1), match.group(0))
        template_text = full_text
        if "ROADWAY_WIDTH_DISPLAY" in tags:
            template_text = re.sub(r"{BRIDGE_INFO_DIASTASEIS_ODOSTRWMATOS_0}\s*m\b", "{ROADWAY_WIDTH_DISPLAY}", template_text)
            template_text = re.sub(r"\+?{Z_HEIGHT}\s*m\b", "{Z_HEIGHT_DISPLAY}", template_text)
        new_text = PLACEHOLDER_RE.sub(repl, template_text)
        if new_text != full_text and paragraph.runs:
            paragraph.runs[0].text = new_text
            for run in paragraph.runs[1:]:
                run.text = ""

    # Pass 2: XML-level replacement for any remaining {TAG} split across XML nodes
    from lxml import etree
    xml_str = etree.tostring(paragraph._element, encoding="unicode")
    if "{" not in xml_str:
        return
    def repl_xml(match: re.Match) -> str:
        return tags.get(match.group(1), match.group(0))
    new_xml = PLACEHOLDER_RE.sub(repl_xml, xml_str)
    if new_xml != xml_str:
        new_el = etree.fromstring(new_xml)
        paragraph._element.getparent().replace(paragraph._element, new_el)


def _iter_paragraphs(doc) -> Iterable:
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p
    for section in doc.sections:
        for container in (section.header, section.footer):
            for p in container.paragraphs:
                yield p
            for table in container.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            yield p


IMAGE_PLACEHOLDER_RE = re.compile(r"\{BRIDGE_INFO_IMAGE\}")


def _download_image(url: str, timeout: int = 30) -> io.BytesIO | None:
    """Download image from URL, return BytesIO or None on failure."""
    try:
        resp = requests.get(url, timeout=timeout, verify=False)
        resp.raise_for_status()
        buf = io.BytesIO(resp.content)
        buf.seek(0)
        return buf
    except Exception as exc:
        print(f"     ! image download failed ({url}): {exc}")
        return None


def _add_picture_safely(run, image_buf, width) -> bool:
    """The picture into ``run`` through bridge_common's docx_pictures, which
    re-encodes what python-docx refuses: many bridge photos on the Bridges
    server are JPEGs saved by Adobe software (11 of the 16 Epirus bridges on
    08/12/2026). False, with the reason printed, when even that fails."""
    try:
        docx_pictures.add_picture(run, image_buf, width=width)
        return True
    except Exception as exc:
        print(f"     ! failed to add image: {type(exc).__name__} {exc}")
        return False


def _replace_image_placeholders(doc, tags: Dict[str, str]) -> None:
    """Find {BRIDGE_INFO_IMAGE} placeholders and replace with the actual image.

    If the image cannot be fetched the placeholder is cleared (left empty).
    """
    primary = tags.get("BRIDGE_INFO_IMAGE", "")
    try:
        extra = json.loads(tags.get("BRIDGE_INFO_IMAGE_URLS") or "[]")
    except (ValueError, TypeError):
        extra = []
    urls = list(dict.fromkeys(url for url in [primary, *(extra if isinstance(extra, list) else [])]
                              if isinstance(url, str) and url))
    buffers = {}
    for paragraph in _iter_paragraphs(doc):
        if "{BRIDGE_INFO_IMAGE}" not in "".join(run.text for run in paragraph.runs):
            continue
        for run in paragraph.runs:
            run.text = ""
        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
        for url in urls:
            if url not in buffers:
                buffers[url] = _download_image(url)
            if buffers[url] and _add_picture_safely(run, buffers[url], Cm(15)):
                break
        else:
            if urls:
                run.text = "[Η εικόνα δεν είναι διαθέσιμη]"


def _add_hyperlink(paragraph, url: str, text: str) -> None:
    """Add a hyperlink with display text to a paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    # Try Hyperlink style; also add explicit color + underline as fallback
    rStyle = OxmlElement('w:rStyle')
    rStyle.set(qn('w:val'), 'Hyperlink')
    rPr.append(rStyle)
    color = OxmlElement('w:color')
    color.set(qn('w:val'), '0563C1')
    rPr.append(color)
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '20')  # 10pt * 2
    rPr.append(sz)
    run.append(rPr)

    t = OxmlElement('w:t')
    t.text = text
    run.append(t)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def _set_col_width(cell, width_cm: float) -> None:
    """Set preferred width of a table cell in cm."""
    tcPr = cell._element.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(int(width_cm * 567)))  # 1 cm = 567 twips
    tcW.set(qn('w:type'), 'dxa')
    # Remove existing tcW if present
    for existing in tcPr.findall(qn('w:tcW')):
        tcPr.remove(existing)
    tcPr.append(tcW)


def add_strain_appendix_section_to_docx(
    doc: Document,
    graphs_dir: Path,
    stats_csv: Path | None = None,
    counter: Counter | None = None,
) -> None:
    """Append Appendix section with remaining strain charts (not in top 25%)."""

    # Add page break before appendix
    p = doc.add_paragraph()
    r = p.add_run()
    r.add_break(docx.enum.text.WD_BREAK.PAGE)

    # Appendix heading
    p = doc.add_paragraph()
    p.style = "Heading 1"
    p.add_run("ΠΑΡΑΡΤΗΜΑ Υπόλοιπες καταγραφές παραμόρφωσης")

    p = doc.add_paragraph(
        "Στο παρόν Παράρτημα παρουσιάζονται οι καταγραφές παραμόρφωσης για τους αισθητήρες "
        "που δεν εμφανίζονται στο κύριο κείμενο (σημείωση: επιλέχθηκαν οι αισθητήρες με τις "
        "μεγαλύτερες απόλυτες τιμές παραμόρφωσης για την κύρια παρουσίαση)."
    )

    # Select remaining strain sensors (not in top 25%)
    remaining_strain_sensors = set()
    if stats_csv and stats_csv.exists():
        df_stats = pd.read_csv(stats_csv, encoding="utf-8-sig")
        df_stats["abs_max"] = df_stats.apply(lambda row: max(abs(row["Ελάχιστη τιμή (με)"]), abs(row["Μέγιστη τιμή (με)"])), axis=1)
        df_sorted = df_stats.sort_values("abs_max", ascending=False)
        n_top = max(1, int(len(df_sorted) * 0.25))
        top_strain_sensors = set(df_sorted.head(n_top)["Αισθητήρας"].str.replace("_strain", "", regex=False))
        all_strain_sensors = set(df_sorted["Αισθητήρας"].str.replace("_strain", "", regex=False))
        remaining_strain_sensors = all_strain_sensors - top_strain_sensors

    if graphs_dir.exists():
        strain_charts = sorted(graphs_dir.glob("*_strain_comp.png"))
        figure_num = 399  # used only without a counter
        for chart_path in strain_charts:
            sensor_name = chart_path.stem.replace("_strain_comp", "")
            # Only show remaining sensors (not in top 25%)
            if remaining_strain_sensors and sensor_name not in remaining_strain_sensors:
                continue
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(chart_path), width=Inches(5.5))
            caption = doc.add_paragraph()
            caption.style = "Caption"
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            caption.paragraph_format.space_before = Pt(0)
            caption.paragraph_format.space_after = Pt(0)
            figure_num = _next_figure_number(counter, figure_num)
            run = caption.add_run(
                f"Σχήμα {figure_num}: Πρωτογενή δεδομένα παραμόρφωσης (raw) "
                f"και διορθωμένα δεδομένα (temperature-compensated) "
                f"(Αισθητήρας: {sensor_name})"
            )
            run.italic = True
            run.font.size = Pt(10)
            run.font.name = "Arial"

            # Add empty line between plots
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_after = Pt(12)

            temp_chart = graphs_dir / f"{sensor_name}_temperature.png"
            if temp_chart.exists():
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.add_run().add_picture(str(temp_chart), width=Inches(5.5))
                caption = doc.add_paragraph()
                caption.style = "Caption"
                caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
                figure_num = _next_figure_number(counter, figure_num)
                run = caption.add_run(
                    f"Σχήμα {figure_num}: Καθημερινές μετρήσεις θερμοκρασίας κατά τη διάρκεια "
                    f"της περιόδου παρακολούθησης (Αισθητήρας: {sensor_name})"
                )
                run.italic = True
                run.font.size = Pt(10)
                run.font.name = "Arial"

    print(f"  [OK] Added strain appendix section")


def _fix_sensor_name_column(table, col_width_cm: float = 4.5, name_font_pt: int = 9) -> None:
    """Set width of col 0 (sensor name) and reduce its font size to avoid wrapping."""
    for row in table.rows:
        cell = row.cells[0]
        _set_col_width(cell, col_width_cm)
        for para in cell.paragraphs:
            for run in para.runs:
                if run.font.size is None or run.font.size > Pt(name_font_pt):
                    run.font.size = Pt(name_font_pt)
            # If no runs but has text (set via cell.text), re-apply via direct XML
            if not para.runs and para.text:
                from docx.oxml.ns import qn as _qn
                from docx.oxml import OxmlElement as _OxmlElement
                r = _OxmlElement('w:r')
                rPr = _OxmlElement('w:rPr')
                sz = _OxmlElement('w:sz')
                sz.set(_qn('w:val'), str(name_font_pt * 2))
                szCs = _OxmlElement('w:szCs')
                szCs.set(_qn('w:val'), str(name_font_pt * 2))
                r.append(rPr)
                t = _OxmlElement('w:t')
                t.text = para.text
                r.append(t)
                para._p.clear()
                para._p.append(r)


def _fix_all_table_columns(table, font_pt: int = 9) -> None:
    """Reduce font size for all columns in a table to avoid wrapping."""
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                for run in para.runs:
                    if run.font.size is None or run.font.size > Pt(font_pt):
                        run.font.size = Pt(font_pt)
                # If no runs but has text (set via cell.text), re-apply via direct XML
                if not para.runs and para.text:
                    from docx.oxml.ns import qn as _qn
                    from docx.oxml import OxmlElement as _OxmlElement
                    r = _OxmlElement('w:r')
                    rPr = _OxmlElement('w:rPr')
                    sz = _OxmlElement('w:sz')
                    sz.set(_qn('w:val'), str(font_pt * 2))
                    szCs = _OxmlElement('w:szCs')
                    szCs.set(_qn('w:val'), str(font_pt * 2))
                    r.append(rPr)
                    t = _OxmlElement('w:t')
                    t.text = para.text
                    r.append(t)
                    para._p.clear()
                    para._p.append(r)


def _replace_google_maps_link(doc, tags: Dict[str, str]) -> None:
    """Find {GOOGLE_MAPS_LINK} and replace with hyperlink displaying 'Google maps link'."""
    url = tags.get("GOOGLE_MAPS_LINK", "")
    if not url:
        return

    for paragraph in _iter_paragraphs(doc):
        full_text = "".join(run.text for run in paragraph.runs)
        if "{GOOGLE_MAPS_LINK}" not in full_text:
            continue

        # Clear all runs
        for run in paragraph.runs:
            run.text = ""

        # Add hyperlink with display text
        _add_hyperlink(paragraph, url, "Google maps link")


def render_docx(template_path: Path, tags: Dict[str, str], out_path: Path | BinaryIO) -> None:
    sanitized = {k: _sanitize_xml(v) for k, v in tags.items()}
    unavailable = "Μη διαθέσιμο"
    for key in ("BRIDGE_INFO_EGSA_X", "BRIDGE_INFO_EGSA_Y"):
        sanitized[key] = sanitized.get(key) or unavailable

    width = sanitized.get("BRIDGE_INFO_DIASTASEIS_ODOSTRWMATOS_0", "").strip()
    width = re.sub(r"(?:\s*(?:μέτρα|μέτρο|(?<=\d)m|\bm))+$", "", width, flags=re.IGNORECASE).strip()
    if width and width[-1].isdigit():
        width = f"{width} m"
    sanitized["ROADWAY_WIDTH_DISPLAY"] = width or unavailable

    height = sanitized.get("Z_HEIGHT", "").strip()
    if re.fullmatch(r"[+−-]?\d+(?:[.,]\d+)?", height):
        height = f"{height} m"
    sanitized["Z_HEIGHT_DISPLAY"] = height or unavailable
    doc = Document(str(template_path))
    # Template Greek was stored double-encoded (UTF-8 read as cp1253); repair
    # it before any text matching -- 'Πίνακας 1' and 'Εικόνα 1' used to come out
    # as 'Ξ\xa0Ξ―Ξ½Ξ±ΞΊΞ±Ο‚ 1' in the delivered reports.
    cover_page.repair_double_encoded_greek(doc)
    # The caption fields' instructions are stored the same way and that pass
    # reads visible text only: «SEQ Πίνακας» / «SEQ Εικόνα» stayed garbled, and
    # Word offers a SEQ name as a caption label (Insert Caption listed
    # 'Ξ\xa0Ξ―Ξ½Ξ±ΞΊΞ±Ο‚').
    for instr in doc.element.body.iter(qn("w:instrText")):
        repaired = cover_page._undouble(instr.text or "")
        if repaired:
            instr.text = repaired
    _replace_image_placeholders(doc, sanitized)
    _replace_google_maps_link(doc, sanitized)
    sanitized["GOOGLE_MAPS_LINK"] = unavailable
    for paragraph in _iter_paragraphs(doc):
        _replace_in_paragraph(paragraph, sanitized)
    if isinstance(out_path, Path):
        out_path.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(out_path))
    else:
        doc.save(out_path)


# ---------------------------------------------------------------------------
# Orchestration
# ---------------------------------------------------------------------------
def safe_filename(name: str) -> str:
    # Allow ASCII alphanumeric, Greek letters, underscore, hyphen, dot
    safe = re.sub(r"[^a-zA-Z0-9_\-.\u0370-\u03FF]+", "_", name)
    # Replace Greek chars with ASCII equivalents for Windows compatibility
    greek_to_ascii = {
        'Α': 'A', 'Β': 'B', 'Γ': 'G', 'Δ': 'D', 'Ε': 'E', 'Ζ': 'Z', 'Η': 'I', 'Θ': 'TH',
        'Ι': 'I', 'Κ': 'K', 'Λ': 'L', 'Μ': 'M', 'Ν': 'N', 'Ξ': 'X', 'Ο': 'O', 'Π': 'P',
        'Ρ': 'R', 'Σ': 'S', 'Τ': 'T', 'Υ': 'Y', 'Φ': 'F', 'Χ': 'CH', 'Ψ': 'PS', 'Ω': 'O',
        'α': 'a', 'β': 'b', 'γ': 'g', 'δ': 'd', 'ε': 'e', 'ζ': 'z', 'η': 'i', 'θ': 'th',
        'ι': 'i', 'κ': 'k', 'λ': 'l', 'μ': 'm', 'ν': 'n', 'ξ': 'x', 'ο': 'o', 'π': 'p',
        'ρ': 'r', 'σ': 's', 'τ': 't', 'υ': 'y', 'φ': 'f', 'χ': 'ch', 'ψ': 'ps', 'ω': 'o',
    }
    for greek, ascii in greek_to_ascii.items():
        safe = safe.replace(greek, ascii)
    return safe


def generate_bridge_docx(
    code_name: str,
    template: Path,
    out_dir: Path,
    extra_tags: dict | None = None,
    bridge_number: int = 1,
    data: dict | None = None,
    session = None,
    csrftoken: str = "",
    region_code: str = "",
    date_range: tuple[str, str] | None = None,
    source_influence_lines: list[InfluenceLine] | None = None,
) -> Path | None:
    """Generate a single per-bridge .docx report.

    Fetches data, renders template, appends all sections.
    If data is provided, skip fetch_bridge() and use the pre-fetched data.
    If session/csrftoken are provided, reuse them for WLS charts (avoids re-login).
    If region_code is provided, save to out_dir/region_code/code_name.docx.
    Returns the output path, or None on failure.

    date_range, as ('YYYY-MM-DD', 'YYYY-MM-DD'), is the period to report on:
    it overrides the Pilot_Date_Start/Finish the bridge API carries per
    sensor, and governs every section that fetches measurements. That is
    what lets a caller (the Smart Bridges GUI) choose the window instead of
    always getting the pilot campaign. Leave it None for the original
    behaviour -- the pilot dates, exactly as before.
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    counter = Counter()
    from_database = measurement_source() == "db"

    # Reset per-bridge API bytes tracker to avoid cumulative counts across bridges
    api_bytes_tracker.reset()
    # Downloads given up on while this report is produced -- the bridge
    # metadata below, every section's measurements -- decide at the end
    # whether a document is saved at all (report_batch.download_failures).
    failures_before = download_failures()

    if data is None:
        data = _cached_fetch_bridge(code_name)
    if not data:
        print(f"     ! fetch failed for {code_name}")
        return None
    data = pilot_dated_metadata(code_name, data)

    if source_influence_lines is None:
        metadata_region = next(iter(data.get("regions", [])), {}).get("region_code", "")
        source_influence_lines = stage_onedrive_influence_lines(
            [code_name], out_dir, region_code=region_code or metadata_region,
        )[code_name]

    tags = build_tag_map(data)
    if extra_tags:
        tags.update(extra_tags)
    out_path = out_dir / f"{code_name}.docx"
    cover = io.BytesIO()
    try:
        render_docx(template, tags, cover)
    except Exception as exc:
        print(f"     ! render failed ({type(exc).__name__}): {exc}")
        return None

    safe_name = safe_filename(code_name)
    all_sensors: list = []
    for region in data.get("regions", []):
        for bridge in region.get("bridges", []):
            for site in bridge.get("sites", []):
                for sensor in site.get("sensors", []):
                    sensor["site_id"] = site.get("site_id")
                    # One spelling from here on, which is also the one the
                    # shared wls_raw_charts and the WLS tables filter on.
                    if _is_water_level_sensor(sensor):
                        sensor["type"] = "waterlevel"
                    all_sensors.append(sensor)

    print(f"     Found {len(all_sensors)} sensors")

    # No data exist before the installation date (the first day of the pilot
    # period), so an explicit window is truncated to it, with a warning.
    if date_range and date_range[0] and date_range[1]:
        date_range = clamp_window(date_range[0], date_range[1],
                                  installation_date(all_sensors), label=code_name)

    # Fast-skip: bridge has no sensors → save early, no heavy processing
    if not all_sensors:
        print(f"     ! No sensors found for {code_name}, skipping data processing")
        cover.seek(0)
        doc = Document(cover)
        _set_doc_font(doc)
        doc.add_paragraph("Η γέφυρα δεν διαθέτει αισθητήρες. Δεν υπάρχουν διαθέσιμα δεδομένα.")
        add_influence_lines_section_to_docx(
            doc, code_name=code_name, data=data, bridge_number=bridge_number,
            source_influence_lines=source_influence_lines,
        )
        add_ellada2_logo(doc)
        report_stamp.stamp(doc, "Pilot")
        save_docx_atomically(doc, out_path)
        try:
            _copy_to_pilot_reports_dir(out_path, region_code)
        except Exception as e:
            print(f"     ! Failed to copy to pilot reports dir: {e}")
        return out_path

    graph_root = REPORT_GRAPH_ROOT.parent / "database" if from_database else REPORT_GRAPH_ROOT
    bridge_graphs = graph_root / safe_name
    bridge_graphs.mkdir(parents=True, exist_ok=True)
    graphs_dir = Path(mkdtemp(prefix="run-", dir=bridge_graphs)) / safe_name
    graphs_dir.mkdir()
    database_checks = {}
    total_mb = None
    unique_site_ids = sorted({s["site_id"] for s in all_sensors if s.get("site_id")})
    try:
        bounds = date_range if date_range and all(date_range) else ()
        if from_database:
            print("     Measurement source: read-only report database")
            database = PilotDatabase(data, graphs_dir)
            with database:
                sensor_result = process_all_sensor_data(all_sensors, graphs_dir, *bounds)
                pilot_finish_for_status = bounds[1] if bounds else sensor_result.get("pilot_finish", "")
                database_checks = database.status_tables(all_sensors, pilot_finish_for_status)
                usage_start = bounds[0] if bounds else sensor_result.get("pilot_start", "")
                if usage_start and pilot_finish_for_status and unique_site_ids:
                    try:
                        total_mb = get_site_data_consumption(
                            usage_start, pilot_finish_for_status, unique_site_ids, select=database.reader.select,
                        )
                    except Exception as exc:
                        print(f"     ! MySQL data consumption failed ({type(exc).__name__})")
                water_sensors = all_sensors
                if bounds:
                    water_sensors = [
                        {**sensor, "Pilot_Date_Start": bounds[0], "Pilot_Date_Finish": bounds[1]}
                        for sensor in all_sensors
                    ]
                generate_wls_charts(water_sensors, graphs_dir, read_samples=database.water_level_samples)
        else:
            sensor_result = process_all_sensor_data(all_sensors, graphs_dir, *bounds)
    except Exception as exc:
        print(f"     ! sensor data processing failed: {exc}")
        sensor_result = {"fetch_failed": {"strain": ["*"], "accel": ["*"]}}

    fetch_failed = sensor_result.get("fetch_failed") or {}
    strain_fetch_failed = fetch_failed.get("strain") or []
    accel_fetch_failed = fetch_failed.get("accel") or []

    pilot_start = sensor_result.get("pilot_start", "")
    pilot_finish = sensor_result.get("pilot_finish", "")
    # An explicit window wins outright, and is applied even when the fetch
    # above failed -- otherwise one failing sensor family would silently
    # drop the whole report back to "no dates" and skip every later section.
    if date_range and date_range[0] and date_range[1]:
        pilot_start, pilot_finish = date_range
        print(f"     Requested dates: {pilot_start} -> {pilot_finish} (overriding pilot dates)")
    # Fallback: extract from sensor metadata if process_all_sensor_data failed
    if not pilot_finish:
        for s in all_sensors:
            pf = s.get("Pilot_Date_Finish", "") or ""
            if pf and not pilot_finish:
                pilot_finish = pf
            ps = s.get("Pilot_Date_Start", "") or ""
            if ps and not pilot_start:
                pilot_start = ps
            if pilot_start and pilot_finish:
                break
    strain_14h_values = {} if from_database else sensor_result.get("strain_14h", {})
    hpa_14h_values = {} if from_database else sensor_result.get("hpa_14h", {})

    # WLS raw charts from the API reuse the regional portal session.
    if not from_database and any(_is_water_level_sensor(sensor) for sensor in all_sensors):
        try:
            wls_session, wls_csrftoken = (session, csrftoken) if session else resensys_login()
            generate_wls_charts(all_sensors, graphs_dir, wls_session, wls_csrftoken)
        except Exception as exc:
            print(f"     ! WLS raw charts failed: {exc}")

    strain_csvs = sorted(graphs_dir.glob("*_strain_stats.csv"))
    accel_csvs = sorted(graphs_dir.glob("*_acceleration_stats.csv"))
    temp_csvs = sorted(graphs_dir.glob("*_temperature_stats.csv"))
    stats_csv = strain_csvs[0] if strain_csvs else graphs_dir / f"{safe_name}_strain_stats.csv"
    accel_stats_csv = accel_csvs[0] if accel_csvs else graphs_dir / f"{safe_name}_acceleration_stats.csv"
    temp_stats_csv = temp_csvs[0] if temp_csvs else graphs_dir / f"{safe_name}_temperature_stats.csv"
    print(f"     stats_csv: {stats_csv} (exists={stats_csv.exists()})")
    print(f"     accel_stats_csv: {accel_stats_csv} (exists={accel_stats_csv.exists()})")
    print(f"     temp_stats_csv: {temp_stats_csv} (exists={temp_stats_csv.exists()})")

    cover.seek(0)
    doc = Document(cover)
    _set_doc_font(doc)
    if from_database:
        doc.add_paragraph(
            "Πηγή διαγραμμάτων και μετρήσεων αισθητήρων: βάση δεδομένων Resensys. "
            "Οι πίνακες κατάστασης δείχνουν την τελευταία διαθέσιμη μέτρηση της τελευταίας "
            "ημέρας της περιόδου, με ώρα UTC."
        )

    # Πλαίσιο ερμηνείας + Συντελεστές: sections 1 and 2, ahead of the
    # template's «Β. Αναλυτική παρουσίαση αποτελεσμάτων ανά γέφυρα».
    # Nothing else in this report is numbered -- the template's own
    # headings are lettered (Β.) and the per-bridge ones counted
    # separately -- so unlike the other three report kinds there is
    # nothing here to renumber. Anchored on the first heading rather
    # than on its text so a retitled template still places them.
    _preamble_anchor = next(
        (p for p in doc.paragraphs
         if p.style is not None and (p.style.name or "").startswith("Heading")
         and p.text.strip()), None)
    if _preamble_anchor is not None:
        report_preamble.insert_before(
            doc, _preamble_anchor, start_number=1, heading_level=2, body_size=10)
    else:
        print("     ! no heading found; Πλαίσιο ερμηνείας/Συντελεστές not inserted")

    # Pre-fetch all checker results in parallel (avoids sequential API calls)
    # The strain/HPA checks only when their table will not show 14:00 values.
    _skip = tuple(k for k, v in (("strain", strain_14h_values), ("hpa", hpa_14h_values)) if v)
    if from_database:
        checker_results = {kind: database_checks.get(kind, {}) for kind in ("battery", "strain", "hpa", "charge", "wls")}
    else:
        checker_results = _run_all_checkers(all_sensors, skip=_skip)

    try:
        _add_pilot_period_paragraph(doc, pilot_start, pilot_finish)
    except Exception as exc:
        print(f"     ! pilot period sentence failed: {exc}")

    for fn, kwargs in [
        (add_deformation_section_to_docx, dict(doc=doc, graphs_dir=graphs_dir, stats_csv=stats_csv, bridge_name=code_name, counter=counter, bridge_number=bridge_number, fetch_failed=strain_fetch_failed)),
        (add_temperature_section_to_docx, dict(doc=doc, graphs_dir=graphs_dir, counter=counter, stats_csv=stats_csv, temp_stats_csv=temp_stats_csv, bridge_number=bridge_number, fetch_failed=strain_fetch_failed)),
        (add_acceleration_section_to_docx, dict(doc=doc, graphs_dir=graphs_dir, accel_stats_csv=accel_stats_csv, bridge_name=code_name, counter=counter, bridge_number=bridge_number, fetch_failed=accel_fetch_failed, accel_notes=sensor_result.get("accel_notes"))),
        (add_wls_raw_section_to_docx, dict(doc=doc, graphs_dir=graphs_dir, sensors=all_sensors, counter=counter, bridge_number=bridge_number)),
        (add_processed_data_section_to_docx, dict(doc=doc, graphs_dir=graphs_dir, counter=counter, bridge_number=bridge_number, strain_fetch_failed=strain_fetch_failed, accel_fetch_failed=accel_fetch_failed)),
        (add_influence_lines_section_to_docx, dict(doc=doc, code_name=code_name, data=data, counter=counter, bridge_number=bridge_number, source_influence_lines=source_influence_lines)),
    ]:
        try:
            fn(**kwargs)
        except Exception as exc:
            print(f"     ! {fn.__name__} failed: {exc}")

    bridge_display_name = tags.get("BRIDGE_INFO_NAME", code_name)

    data_usage_mb = ""
    if pilot_start and pilot_finish and unique_site_ids:
        if not from_database:
            try:
                total_mb = get_site_data_consumption(pilot_start, pilot_finish, unique_site_ids)
            except Exception as exc:
                print(f"     ! MySQL data consumption failed ({type(exc).__name__})")
        # A total of zero is a consumption table without rows for the period
        # (ΔΕ_006, site 49-09, summer 2025), not a site that used no data:
        # the report says «δεν ήταν διαθέσιμη» and not «0.0000 MB». No
        # fallback figure either: the bytes this run downloaded from the API
        # used to be printed as "(est.)", the report's own traffic and not
        # the gateways' cellular consumption.
        if total_mb is not None and total_mb <= 0:
            print(f"     ! MySQL has no consumption rows for sites {unique_site_ids} in the period")
        elif total_mb is not None:
            data_usage_mb = f"{total_mb:.4f}"
            print(f"     Data consumption (MySQL): {data_usage_mb} MB for sites {unique_site_ids}")
        if not data_usage_mb:
            print("     ! Data consumption not available (MySQL); the report says so")

    for fn, kwargs in [
        (add_data_devices_section_to_docx, dict(doc=doc, bridge_name=bridge_display_name, data_usage_mb=data_usage_mb, chart_start=pilot_start, chart_end=pilot_finish, sensors=all_sensors, counter=counter, bridge_number=bridge_number)),
        (add_battery_section_to_docx, dict(doc=doc, sensors=all_sensors, counter=counter, bridge_number=bridge_number, precomputed=checker_results.get("battery"), pilot_finish=pilot_finish)),
        # RSSI disabled — server-side bug in /rssi_status endpoint (2025-07-30)
        # (add_signal_section_to_docx, dict(doc=doc, sensors=all_sensors, counter=counter, bridge_number=bridge_number, pilot_finish=pilot_finish)),
        (add_strain_section_to_docx, dict(doc=doc, sensors=all_sensors, counter=counter, bridge_number=bridge_number, strain_14h=strain_14h_values, precomputed=checker_results.get("strain"), pilot_finish=pilot_finish, fetch_failed=strain_fetch_failed)),
        (add_hpa_section_to_docx, dict(doc=doc, sensors=all_sensors, counter=counter, bridge_number=bridge_number, hpa_14h=hpa_14h_values, precomputed=checker_results.get("hpa"), pilot_finish=pilot_finish, fetch_failed=accel_fetch_failed)),
        (add_charge_section_to_docx, dict(doc=doc, sensors=all_sensors, counter=counter, bridge_number=bridge_number, precomputed=checker_results.get("charge"), pilot_finish=pilot_finish)),
        (add_wls_section_to_docx, dict(doc=doc, sensors=all_sensors, counter=counter, bridge_number=bridge_number, precomputed=checker_results.get("wls"), pilot_finish=pilot_finish)),
    ]:
        try:
            fn(**kwargs)
        except Exception as exc:
            print(f"     ! {fn.__name__} failed: {exc}")

    # No report with missing data (17/11/2026, the rule every generator
    # applies): a document with a section's measurements absent is not a
    # report, and one on disk is taken for finished by the next run and by
    # the reader. The cover rendered above is removed too. A server-side
    # failure is retried by the batch runner (run_with_deferral); a 4xx
    # needs the request or the credentials corrected first.
    failed_downloads = download_failures() - failures_before
    missing = sorted(set(strain_fetch_failed) | set(accel_fetch_failed))
    if failed_downloads or missing:
        which = ", ".join(str(m) for m in missing) if missing and "*" not in missing else "sensor data"
        print(f"     [NOT ISSUED] {out_path.name}: data missing ({failed_downloads} failed "
              f"download(s); {which}); report not saved. Run it again later.")
        return None

    add_ellada2_logo(doc)
    version = report_stamp.stamp(doc, "Pilot DB" if from_database else "Pilot")
    try:
        save_docx_atomically(doc, out_path)
    except Exception as exc:  # noqa: BLE001 - a failed save is not a report
        print(f"     ! save failed ({type(exc).__name__}): {exc}")
        return None
    print(f"     Version: {version}")  # after the save: a print can never cost the report
    try:
        _copy_to_pilot_reports_dir(out_path, region_code)
    except Exception as e:
        print(f"     ! Failed to copy to pilot reports dir: {e}")
    return out_path


def process(excel: Path, template: Path, out_dir: Path, column: str | int,
            sheet: str | None, skip_header: bool, dump_tags: bool,
            api_code_name: str | None = None) -> None:
    """Read code_names from Excel or API and generate bridge reports."""
    if api_code_name:
        print(f"Fetching site list from API for '{api_code_name}'...")
        try:
            site_ids = fetch_site_ids(api_code_name)
        except Exception as exc:
            print(f"! Failed to fetch site list: {exc}")
            return
        code_names = site_ids
        print(f"Found {len(code_names)} sites from API.")
        # Pre-login for site name lookups (needed when using --api-code-name)
        session, csrftoken = None, ""
        try:
            from bridge_info import get_site_name
            session, csrftoken = resensys_login()
        except Exception as exc:
            print(f"! resensys_login failed (site names may be unavailable): {exc}")
    else:
        code_names = read_code_names(excel, column=column, sheet=sheet,
                                     skip_header=skip_header)
        if not code_names:
            print("No code_names found in Excel.")
            return

    print(f"Found {len(code_names)} bridges.")

    def _one_bridge(job):
        idx, code_name = job
        print(f"  -> {code_name}")
        bridge_data = None
        if dump_tags:
            try:
                bridge_data = _cached_fetch_bridge(code_name)
                tags = build_tag_map(bridge_data)
                debug_path = out_dir / f"{safe_filename(code_name)}.tags.json"
                debug_path.parent.mkdir(parents=True, exist_ok=True)
                debug_path.write_text(
                    json.dumps(tags, ensure_ascii=False, indent=2),
                    encoding="utf-8",
                )
            except Exception as exc:
                print(f"     ! dump_tags failed: {exc}")
        try:
            generate_bridge_docx(
                code_name=code_name,
                template=template,
                out_dir=out_dir,
                bridge_number=idx,
                data=bridge_data,
            )
        except Exception as exc:
            print(f"     ! generate_bridge_docx failed for {code_name}: {exc}")

    # A bridge during which the server gave up on a request (a fetcher's
    # note_gave_up) is set aside and generated again after the others --
    # report_batch.py, shared by every bridge-report project.
    _done, still_unavailable, _errors = run_with_deferral(
        list(enumerate(code_names, start=1)), _one_bridge,
        describe=lambda job: job[1], log=lambda m: print(f"  {m}"))
    for _idx, code_name in still_unavailable:
        print(f"  ! {code_name}: the server was still unavailable on the last retry -- its "
              "report was NOT issued (data missing); run it again later.")


def add_deformation_section_to_docx(
    doc: Document,
    graphs_dir: Path,
    stats_csv: Path | None = None,
    bridge_name: str = "",
    counter: Counter | None = None,
    bridge_number: int = 1,
    fetch_failed: list | None = None,
) -> None:
    """Append section 1.1 (deformation) to the document, after the bridge content."""

    # Remove any leftover {DEFORMATION_SECTION} placeholder paragraphs
    body = doc.element.body
    for para in doc.paragraphs:
        full_text = "".join(run.text for run in para.runs) or para.text
        if "{DEFORMATION_SECTION}" in full_text:
            body.remove(para._element)
            break

    # Insert before sectPr (same pattern as temperature section)
    children = list(body)
    anchor_el = children[-2] if children[-1].tag.endswith('}sectPr') and len(children) > 1 else children[-1]

    def ins(new_p):
        nonlocal anchor_el
        anchor_el.addnext(new_p._element)
        anchor_el = new_p._element

    # 1.1 heading
    p_heading = doc.add_paragraph()
    p_heading.style = "Heading 4"  # second level, as x.2 and x.3 (it was Heading 5)
    run = p_heading.add_run(f"{bridge_number}.1 Πρωτογενή δεδομένα (Raw Data)")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p_heading)

    # 1.1.1 heading
    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.1.1 Καταγραφές παραμόρφωσης")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p)

    p = doc.add_paragraph(
        "Παρακάτω παρουσιάζονται συνοπτικά οι μετρήσεις παραμορφώσεων που καταγράφηκαν "
        "ανά αισθητήρα κατά την περίοδο της Πιλοτικής Λειτουργίας. Οι καταγραφές συνοψίζονται "
        "στον παρακάτω Πίνακα."
        + _strain_selection_sentence(_strain_selection(stats_csv)[1])
    )
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    ins(p)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 32
    p_cap.add_run(f"Πίνακας {table_num}: Σύνοψη μετρήσεων παραμόρφωσης ανά αισθητήρα").italic = True
    ins(p_cap)

    if stats_csv and stats_csv.exists():
        df = pd.read_csv(stats_csv, encoding="utf-8-sig")
        headers = list(df.columns)
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            cell = hdr_cells[i]
            cell.text = header
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    run.font.bold = True
                    run.font.size = Pt(10)
                    run.font.name = "Arial"
            tcPr = cell._element.get_or_add_tcPr()
            shd = OxmlElement('w:shd')
            shd.set(qn('w:fill'), 'B4C6E7')
            tcPr.append(shd)
        for _, row in df.iterrows():
            row_cells = table.add_row().cells
            for i, val in enumerate(row):
                cell_text = shorten_sensor_name(str(val)) if i == 0 else str(val)
                row_cells[i].text = cell_text
                for para in row_cells[i].paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in para.runs:
                        run.font.size = Pt(10)
                        run.font.name = "Arial"
        anchor_el.addnext(table._tbl)
        anchor_el = table._tbl
    else:
        p = doc.add_paragraph(_missing_data_text("(Δεν βρέθηκαν δεδομένα στατιστικών)", "strain", fetch_failed))
        ins(p)

    if stats_csv and stats_csv.exists() and _fetch_failed_note(fetch_failed):
        p = doc.add_paragraph(_fetch_failed_note(fetch_failed))
        ins(p)

    p = doc.add_paragraph()
    ins(p)

    # The sensors shown here: the four with the largest relative variation
    top_strain_sensors = set()
    top_strain_sensors, _n_strain = _strain_selection(stats_csv)

    # Check if there are strain charts
    has_charts = False
    if graphs_dir.exists():
        strain_charts = sorted(graphs_dir.glob("*_strain.png"))
        for chart_path in strain_charts:
            sensor_name = chart_path.stem.replace("_strain", "")
            # Only show top 4 sensors in main section
            if top_strain_sensors and sensor_name not in top_strain_sensors:
                continue
            has_charts = True
            break

    # One statement per cause: when the table above already says the fetch
    # failed, the same sentence is not repeated for the charts.
    if not has_charts and not (fetch_failed and not (stats_csv and stats_csv.exists())):
        p = doc.add_paragraph("Δεν έχει διαγράμματα παραμόρφωσης.")
        ins(p)

    if graphs_dir.exists():
        strain_charts = sorted(graphs_dir.glob("*_strain.png"))
        figure_num = 152  # used only without a counter
        for chart_path in strain_charts:
            sensor_name = chart_path.stem.replace("_strain", "")
            # Only show top 4 sensors in main section
            if top_strain_sensors and sensor_name not in top_strain_sensors:
                continue
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(chart_path), width=Inches(5.5))
            ins(p)
            caption = doc.add_paragraph()
            caption.style = "Caption"
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            caption.paragraph_format.space_before = Pt(0)
            caption.paragraph_format.space_after = Pt(0)
            figure_num = _next_figure_number(counter, figure_num)
            run = caption.add_run(
                f"Σχήμα {figure_num}: Πρωτογενή δεδομένα παραμόρφωσης (raw) "
                f"(Αισθητήρας: {sensor_name})"
            )
            run.italic = True
            run.font.size = Pt(10)
            run.font.name = "Arial"
            ins(caption)

            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_after = Pt(12)
            ins(p_space)

    # Add page break after section
    add_page_break(doc)

    print(f"  [OK] Added deformation section")


def add_temperature_section_to_docx(
    doc: Document,
    graphs_dir: Path,
    counter: Counter | None = None,
    stats_csv: Path | None = None,
    temp_stats_csv: Path | None = None,
    bridge_number: int = 1,
    fetch_failed: list | None = None,
) -> None:
    """Append 1.1.2 temperature section after the last element in the document body."""
    body = doc.element.body
    children = list(body)
    anchor_el = children[-2] if children[-1].tag.endswith('}sectPr') and len(children) > 1 else children[-1]

    def ins(new_p):
        nonlocal anchor_el
        anchor_el.addnext(new_p._element)
        anchor_el = new_p._element

    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.1.2 Καταγραφές θερμοκρασίας")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p)

    p = doc.add_paragraph(
        "Παρακάτω παρουσιάζονται οι καθημερινές μετρήσεις θερμοκρασίας που καταγράφηκαν κατά την περίοδο της Πιλοτικής Λειτουργίας. "
        "Οι καταγραφές συνοψίζονται στον παρακάτω Πίνακα. Οι τιμές αφορούν τις καταγραφές από το εσωτερικό θερμόμετρο κάθε αισθητήρα παραμόρφωσης. "
        "Οι καταγραφές που δείχνονται αφορούν τους ίδιους αισθητήρες που παρουσιάζονται στα διαγράμματα παραμόρφωσης."
    )
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    ins(p)

    p = doc.add_paragraph()
    ins(p)

    # Add temperature statistics table for all strain sensors
    if temp_stats_csv and temp_stats_csv.exists():
        df_temp_stats = pd.read_csv(temp_stats_csv, encoding="utf-8-sig")
        headers = list(df_temp_stats.columns)

        p_cap = doc.add_paragraph()
        p_cap.style = "Caption"
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        table_num = counter.next_table() if counter else 2
        p_cap.add_run(f"Πίνακας {table_num}: Σύνοψη μετρήσεων θερμοκρασίας για κάθε αισθητήρα παραμόρφωσης").italic = True
        ins(p_cap)

        table = doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            cell = hdr_cells[i]
            cell.text = header
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    run.font.bold = True
                    run.font.size = Pt(10)
                    run.font.name = "Arial"
            tcPr = cell._element.get_or_add_tcPr()
            shd = OxmlElement('w:shd')
            shd.set(qn('w:fill'), 'B4C6E7')
            tcPr.append(shd)
        for _, row in df_temp_stats.iterrows():
            row_cells = table.add_row().cells
            for i, val in enumerate(row):
                cell_text = shorten_sensor_name(str(val)) if i == 0 else str(val)
                row_cells[i].text = cell_text
                for para in row_cells[i].paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in para.runs:
                        run.font.size = Pt(10)
                        run.font.name = "Arial"
        anchor_el.addnext(table._tbl)
        anchor_el = table._tbl

    p = doc.add_paragraph()
    ins(p)

    # Build top-sensor filter matching section 1.1.1 (top 4 sensors)
    top_strain_sensors: set[str] = set()
    top_strain_sensors, _n_strain = _strain_selection(stats_csv)

    # Check if there are temperature charts
    has_charts = False
    if graphs_dir.exists():
        temp_charts = sorted(graphs_dir.glob("*_temperature.png"))
        for chart_path in temp_charts:
            sensor_name = chart_path.stem.replace("_temperature", "")
            if top_strain_sensors and sensor_name not in top_strain_sensors:
                continue
            has_charts = True
            break

    if not has_charts:
        p = doc.add_paragraph(_missing_data_text("Δεν έχει διαγράμματα θερμοκρασίας.", "temperature", fetch_failed))
        ins(p)

    if graphs_dir.exists():
        temp_charts = sorted(graphs_dir.glob("*_temperature.png"))
        figure_num = 159  # used only without a counter
        for chart_path in temp_charts:
            sensor_name = chart_path.stem.replace("_temperature", "")
            if top_strain_sensors and sensor_name not in top_strain_sensors:
                continue
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(chart_path), width=Inches(5.5))
            ins(p)
            caption = doc.add_paragraph()
            caption.style = "Caption"
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            figure_num = _next_figure_number(counter, figure_num)
            run = caption.add_run(
                f"Σχήμα {figure_num}: Καθημερινές μετρήσεις θερμοκρασίας κατά τη διάρκεια "
                f"της περιόδου παρακολούθησης (Αισθητήρας: {sensor_name})"
            )
            run.italic = True
            run.font.size = Pt(10)
            run.font.name = "Arial"
            ins(caption)

            # Add empty line between plots
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_after = Pt(12)
            ins(p_space)

    # Add page break after section
    add_page_break(doc)

    print(f"  [OK] Added temperature section")


def add_acceleration_section_to_docx(
    doc: Document,
    graphs_dir: Path,
    accel_stats_csv: Path | None = None,
    bridge_name: str = "",
    counter: Counter | None = None,
    bridge_number: int = 1,
    fetch_failed: list | None = None,
    accel_notes: list | None = None,
) -> None:
    """Append 1.1.3 acceleration section after the last element in the document body."""
    body = doc.element.body
    children = list(body)
    # anchor = last non-sectPr element
    anchor_el = children[-2] if children[-1].tag.endswith('}sectPr') and len(children) > 1 else children[-1]

    def ins(new_p):
        nonlocal anchor_el
        anchor_el.addnext(new_p._element)
        anchor_el = new_p._element

    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.1.3 Καταγραφές επιτάχυνσης")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p)

    p = doc.add_paragraph(
        "Στον παρακάτω πίνακα παρουσιάζονται, για κάθε συσκευή και για κάθε άξονα μέτρησης, ο μέσος όρος, η ελάχιστη και η μέγιστη τιμή της επιτάχυνσης, καθώς και η διακύμανση (μέγιστη − ελάχιστη τιμή) στο εξεταζόμενο διάστημα."
    )
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    ins(p)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 33
    p_cap.add_run(f"Πίνακας {table_num}: Σύνοψη μετρήσεων επιτάχυνσης ανά συσκευή και άξονα").italic = True
    ins(p_cap)

    if accel_stats_csv and accel_stats_csv.exists():
        df = pd.read_csv(accel_stats_csv, encoding="utf-8-sig")
        headers = list(df.columns)
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            cell = hdr_cells[i]
            cell.text = header
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    run.font.bold = True
                    run.font.size = Pt(10)
                    run.font.name = "Arial"
            tcPr = cell._element.get_or_add_tcPr()
            shd = OxmlElement('w:shd')
            shd.set(qn('w:fill'), 'B4C6E7')
            tcPr.append(shd)
        for _, row in df.iterrows():
            row_cells = table.add_row().cells
            for i, val in enumerate(row):
                cell_text = shorten_sensor_name(str(val)) if i == 0 else str(val)
                row_cells[i].text = cell_text
                for para in row_cells[i].paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        anchor_el.addnext(table._tbl)
        anchor_el = table._tbl
    else:
        p = doc.add_paragraph(_missing_data_text("(Δεν βρέθηκαν δεδομένα επιτάχυνσης)", "accel", fetch_failed))
        ins(p)

    if accel_stats_csv and accel_stats_csv.exists() and _fetch_failed_note(fetch_failed):
        p = doc.add_paragraph(_fetch_failed_note(fetch_failed))
        ins(p)
    for note in (accel_notes or []):
        p = doc.add_paragraph(note)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        ins(p)

    p = doc.add_paragraph()
    ins(p)

    p = doc.add_paragraph(
        "Οι μη επεξεργασμένες καταγραφές της επιτάχυνσης δίνονται παρακάτω για κάθε συσκευή για τους τρεις άξονες. Οι επιταχυνσιογράφοι βρίσκονται σε κατάσταση αναμονής (idle mode) και ενεργοποιούνται κάθε 6 ώρες, εκτός αν υπάρξει υπέρβαση του προκαθορισμένου επιπέδου ενεργοποίησης (trigger level)."
    )
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    ins(p)

    if graphs_dir.exists():
        accel_charts = sorted([p for p in graphs_dir.glob("*_acceleration.png") if not p.name.startswith('_')])
        figure_num = 162  # used only without a counter
        for chart_path in accel_charts:
            stem = chart_path.stem.replace("_acceleration", "")
            # stem may be e.g. "SENSOR_NAME_hpax" or "SENSOR_NAME_hpay"
            for _tag in ("_hpax", "_hpay", "_hpaz"):
                if stem.endswith(_tag):
                    axis_label = _tag.lstrip("_").upper()  # HPAX / HPAY / HPAZ
                    axis_label = axis_label[:3] + "-" + axis_label[3:]  # HPA-X / HPA-Y / HPA-Z
                    sensor_name = stem[: -len(_tag)] + f" ({axis_label})"
                    break
            else:
                continue  # skip charts without HPA-X/Y/Z axis tag (remnants)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(chart_path), width=Inches(5.5))
            ins(p)
            caption = doc.add_paragraph()
            caption.style = "Caption"
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            figure_num = _next_figure_number(counter, figure_num)
            run = caption.add_run(
                f"Σχήμα {figure_num}: Πρωτογενείς καταγραφές επιτάχυνσης (Αισθητήρας: {sensor_name})"
            )
            run.italic = True
            run.font.size = Pt(10)
            run.font.name = "Arial"
            ins(caption)

            # Add empty line between plots
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_after = Pt(12)
            ins(p_space)

    # Add page break after section
    add_page_break(doc)

    print(f"  [OK] Added acceleration section")


def add_wls_raw_section_to_docx(
    doc: Document,
    graphs_dir: Path,
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
) -> None:
    """Append section 1.1.4 (water level raw data charts) after the last element in the document body.
    Shows charts for waterlevel sensors; if none exist, inserts an empty-section notice.
    """
    body = doc.element.body
    children = list(body)
    anchor_el = children[-2] if children[-1].tag.endswith('}sectPr') and len(children) > 1 else children[-1]

    def ins(new_p):
        nonlocal anchor_el
        anchor_el.addnext(new_p._element)
        anchor_el = new_p._element

    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.1.4 Καταγραφές στάθμης ύδατος")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p)

    wls_sensors = [s for s in (sensors or []) if _is_water_level_sensor(s)]

    if not wls_sensors:
        p = doc.add_paragraph("Η γέφυρα δεν έχει αισθητήρες μέτρησης της στάθμης υδάτων.")
        ins(p)
        print(f"  [OK] Added WLS raw section (no sensors)")
        return

    wls_charts = sorted(graphs_dir.glob("*_wls.png")) if graphs_dir.exists() else []
    if not wls_charts:
        # The sensors exist but no chart was drawn (no portal login, or the
        # portal had nothing): say so, instead of announcing charts that do
        # not follow (before 08/12/2026).
        p = doc.add_paragraph(
            "Οι καταγραφές στάθμης υδάτων δεν ήταν διαθέσιμες κατά τη σύνταξη της αναφοράς."
        )
        ins(p)
        add_page_break(doc)
        print("  [OK] Added WLS raw section (sensors, but no chart)")
        return

    p = doc.add_paragraph(
        "Παρακάτω παρουσιάζονται οι καταγραφές στάθμης υδάτων που καταγράφηκαν "
        "κατά την περίοδο της Πιλοτικής Λειτουργίας."
    )
    ins(p)

    p = doc.add_paragraph()
    ins(p)

    if wls_charts:
        figure_num = 0  # used only without a counter
        for chart_path in wls_charts:
            sensor_name = chart_path.stem.replace("_wls", "")
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(chart_path), width=Inches(5.5))
            ins(p)
            caption = doc.add_paragraph()
            caption.style = "Caption"
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            figure_num = _next_figure_number(counter, figure_num)
            run = caption.add_run(
                f"Σχήμα {figure_num}: Καταγραφή στάθμης υδάτων (Αισθητήρας: {sensor_name})"
            )
            run.italic = True
            run.font.size = Pt(10)
            run.font.name = "Arial"
            ins(caption)

            # Add empty line between plots
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_after = Pt(12)
            ins(p_space)

    # Add page break after section
    add_page_break(doc)

    print(f"  [OK] Added WLS raw section")


def add_processed_data_section_to_docx(
    doc: Document,
    graphs_dir: Path,
    counter: Counter | None = None,
    bridge_number: int = 1,
    strain_fetch_failed: list | None = None,
    accel_fetch_failed: list | None = None,
) -> None:
    """Append section 1.2 (processed/algorithmic results) after the last element in the document body."""
    body = doc.element.body
    children = list(body)
    anchor_el = children[-2] if children[-1].tag.endswith('}sectPr') and len(children) > 1 else children[-1]

    def ins(new_p):
        nonlocal anchor_el
        anchor_el.addnext(new_p._element)
        anchor_el = new_p._element

    # Section 1.2
    p = doc.add_paragraph()
    p.style = "Heading 4"
    run = p.add_run(f"{bridge_number}.2 Αποτελέσματα επεξεργασμένων μετρήσεων με χρήση αλγορίθμων")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p)

    p = doc.add_paragraph(
        "Κατά την διάρκεια της περιόδου παρακολούθησης αναγνωρίζονται τα «Γεγονότα» (events), που έλαβαν "
        "χώρα ως τμήματα των σημάτων επιτάχυνσης κάθε αισθητήρα. Τα κομμάτια αυτά του σήματος αναγνωρίζονται "
        "εφαρμόζοντας έναν αλγόριθμο που εντοπίζει τα ενεργά τμήματα με ένα κινούμενο παράθυρο (moving window) "
        "που αναγνωρίζει τα σημεία που στο σήμα υπάρχει σημαντική ενέργεια."
    )
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    ins(p)

    # Section 1.2.1
    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.2.1 Καταγραφές παραμόρφωσης")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p)

    # The sensors shown here: the four with the largest relative variation
    top_strain_sensors = set()
    # Read stats from CSV to determine top sensors
    stats_csv_path = None
    if graphs_dir.exists():
        strain_csvs = sorted(graphs_dir.glob("*_strain_stats.csv"))
        stats_csv_path = strain_csvs[0] if strain_csvs else None
    
    top_strain_sensors, _n_strain = _strain_selection(stats_csv_path)

    # Check if there are strain comp charts
    has_charts = False
    if graphs_dir.exists():
        comp_charts = sorted(graphs_dir.glob("*_strain_comp.png"))
        for chart_path in comp_charts:
            sensor_name = chart_path.stem.replace("_strain_comp", "")
            # Only show top 4 sensors
            if top_strain_sensors and sensor_name not in top_strain_sensors:
                continue
            has_charts = True
            break

    if has_charts:
        p = doc.add_paragraph(
            "Η αρχική σειρά δείχνει τα ίδια σημεία με την προβολή All Points του web portal για την "
            "πιλοτική περίοδο. Για τη θερμοκρασιακή διόρθωση, ο συντελεστής Theil–Sen και η μέση "
            "θερμοκρασία αναφοράς υπολογίζονται από τα ζεύγη μετρήσεων μετά τον έλεγχο ποιότητας. "
            "Η διόρθωση παρουσιάζεται στην ίδια κλίμακα παραμόρφωσης, όπου υπάρχει αντίστοιχη "
            "μέτρηση θερμοκρασίας εντός δύο ωρών."
        )
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        ins(p)
    else:
        p = doc.add_paragraph(_missing_data_text("Δεν έχει διαγράμματα παραμόρφωσης.", "strain", strain_fetch_failed))
        ins(p)

    # Add strain comp charts (only top 4 sensors)
    if graphs_dir.exists():
        comp_charts = sorted(graphs_dir.glob("*_strain_comp.png"))
        figure_num = 172  # used only without a counter
        for chart_path in comp_charts:
            sensor_name = chart_path.stem.replace("_strain_comp", "")
            # Only show top 4 sensors
            if top_strain_sensors and sensor_name not in top_strain_sensors:
                continue
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(chart_path), width=Inches(5.5))
            ins(p)
            caption = doc.add_paragraph()
            caption.style = "Caption"
            caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            figure_num = _next_figure_number(counter, figure_num)
            run = caption.add_run(
                f"Σχήμα {figure_num}: Αρχική καταγραφή παραμόρφωσης και θερμοκρασιακή διόρθωση όπου είναι διαθέσιμη (Αισθητήρας: {sensor_name})"
            )
            run.italic = True
            run.font.size = Pt(10)
            run.font.name = "Arial"
            ins(caption)

            # Add empty line between plots
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_after = Pt(12)
            ins(p_space)

    # Section 1.2.2
    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.2.2 Καταγραφές επιτάχυνσης")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)
    ins(p)

    # Check if there are acceleration charts
    has_charts = False
    if graphs_dir.exists():
        highrate_charts = sorted(graphs_dir.glob("*_accel_highrate.png"))
        for chart_path in highrate_charts:
            stem = chart_path.stem
            if "_hpaz" in stem.lower():
                has_charts = True
                break

    if has_charts:
        p = doc.add_paragraph(
            "Κατά την διάρκεια της περιόδου παρακολούθησης αναγνωρίζονται τα «Γεγονότα» (events), που έλαβαν "
            "χώρα ως τμήματα των σημάτων επιτάχυνσης στα οποία σημειώθηκε υπέρβαση ενός κατωφλιού που ορίζεται ως το επίπεδο "
            "ενεργοποίησης (trigger level) κάθε αισθητήρα. Τα κομμάτια αυτά του σήματος αναγνωρίζονται "
            "εφαρμόζοντας έναν αλγόριθμο που εντοπίζει τα ενεργά τμήματα με ένα κινούμενο παράθυρο (moving window) "
            "που αναγνωρίζει τα σημεία που στο σήμα υπάρχει σημαντική ενέργεια. "
            "Στα παρακάτω διαγράμματα παρουσιάζονται οι καταγραφές επιτάχυνσης υψηλής συχνότητας ανά αισθητήρα κατά την περίοδο της Πιλοτικής Λειτουργίας. "
            "Για κάθε αισθητήρα σημειώνεται η κορυφαία τιμή επιτάχυνσης (Peak) που καταγράφηκε. "
            "Εξετάζονται μόνο οι καταγραφές κατά τον άξονα Ζ που αντιστοιχούν σε φορτία κυκλοφορίας και δείχνονται τα τέσσερα σημαντικότερα Γεγονότα για κάθε αισθητήρα επιτάχυνσης."
        )
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        ins(p)
    else:
        p = doc.add_paragraph(_missing_data_text(
            # Acceleration was recorded but nothing in it qualified as an event:
            # a finding of its own, not the absence of charts.
            "Κατά την περίοδο της Πιλοτικής Λειτουργίας δεν καταγράφηκε γεγονός επιτάχυνσης "
            "πάνω από το κατώφλι ανίχνευσης."
            if any(graphs_dir.glob("*_acceleration_stats.csv"))
            else "Δεν έχει διαγράμματα επιτάχυνσης.",
            "accel", accel_fetch_failed))
        ins(p)

    if graphs_dir.exists():
        highrate_charts = sorted(graphs_dir.glob("*_accel_highrate.png"))
        figure_num_accel = 226  # used only without a counter
        
        # Group charts by sensor and limit to max 4 events per sensor
        sensor_events = {}
        for chart_path in highrate_charts:
            stem = chart_path.stem
            if "_hpaz" not in stem.lower():
                continue
            sensor_name = re.sub(r"_accel_highrate$", "", stem)
            display_name = re.sub(r"_hpa[xyz].*", "", sensor_name, flags=re.IGNORECASE)
            evt_match = re.search(r"_evt(\d+)", sensor_name, re.IGNORECASE)
            evt_num = int(evt_match.group(1)) if evt_match else 0
            
            if display_name not in sensor_events:
                sensor_events[display_name] = []
            sensor_events[display_name].append((evt_num, chart_path, sensor_name))
        
        # Sort events by event number and limit to 4 per sensor
        for display_name, events in sensor_events.items():
            events.sort(key=lambda x: x[0])
            events = events[:4]  # Limit to max 4 events
            
            for evt_num, chart_path, sensor_name in events:
                evt_label = f" (Γεγονός {evt_num + 1})"
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.add_run().add_picture(str(chart_path), width=Inches(5.5))
                ins(p)
                caption = doc.add_paragraph()
                caption.style = "Caption"
                caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
                figure_num_accel = _next_figure_number(counter, figure_num_accel)
                run = caption.add_run(
                    f"Σχήμα {figure_num_accel}: Καταγραφή επιτάχυνσης υψηλής συχνότητας (Αισθητήρας: {display_name}{evt_label})"
                )
                run.italic = True
                run.font.size = Pt(10)
                run.font.name = "Arial"
                ins(caption)

    # Add page break after section
    add_page_break(doc)

    print(f"  [OK] Added processed data section")


def _insert_after_paragraph(anchor_para, new_element) -> None:
    """Insert an XML element immediately after anchor_para in the document body."""
    anchor_para._element.addnext(new_element)


def add_data_devices_section_to_docx(
    doc: Document,
    bridge_name: str = "",
    data_usage_mb: str = "",
    chart_start: str = "",
    chart_end: str = "",
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
) -> None:
    """Append section 1.4 (data consumption + sensor table) at end of document body."""

    # Count device types from bridge API sensor metadata
    strain_count = 0
    accel_count = 0
    gw_count = 0
    wl_count = 0
    
    if sensors:
        # Count devices by type from the bridge API sensor metadata (no extra API calls)
        for s in sensors:
            stype = (s.get("type") or "").lower()
            code_name = (s.get("Code_name") or s.get("code_name") or "").lower()
            if stype == "strain" or "strain" in stype:
                strain_count += 1
            elif stype in ("accelerometer", "accel") or "-ac-" in code_name:
                accel_count += 1
            elif stype in ("gw", "snmx", "snmx gateway", "gateway", "gateaway"):
                gw_count += 1
            elif _is_water_level_sensor(s):
                wl_count += 1
        # The bridge API lists the sensors of each site, not the SeniMax
        # gateway they report through, so counting gateway-typed sensors
        # gave 0 for every bridge. One site is one gateway.
        gw_count = max(gw_count, len({s.get("site_id") for s in sensors if s.get("site_id")}))

    print(f"     DEBUG sensors section: strain={strain_count} accel={accel_count} gw={gw_count} total_sensors={len(sensors) if sensors else 0}")

    mb_text = data_usage_mb if data_usage_mb else "______"
    start_text = _format_date_el(chart_start) if chart_start else "______"
    end_text = _format_date_el(chart_end) if chart_end else "______"
    bridge_display = bridge_name if bridge_name else ""

    p = doc.add_paragraph()
    p.style = "Heading 4"  # second level, as x.2 and x.3 (it was Heading 5)
    run = p.add_run(f"{bridge_number}.4 Κατανάλωση όγκου δεδομένων και κατάσταση συσκευών")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.4.1 Κατανάλωση όγκου δεδομένων")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    # The bridge name goes in brackets: a fixed article in front of it
    # ("Στη Φόνισσα 1", "Στη Γεφύρι ...") is wrong for most names.
    name_text = f" ({bridge_display})" if bridge_display else ""
    if data_usage_mb:
        p = doc.add_paragraph(
            f"Κατά την περίοδο παρακολούθησης μεταξύ {start_text} και {end_text} UTC "
            f"χρησιμοποιήθηκαν {mb_text} MB κυψελοειδών δεδομένων{name_text}."
        )
    else:
        p = doc.add_paragraph(
            f"Η κατανάλωση κυψελοειδών δεδομένων για την περίοδο παρακολούθησης μεταξύ "
            f"{start_text} και {end_text} UTC{name_text} δεν ήταν διαθέσιμη κατά τη σύνταξη της αναφοράς."
        )
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for run in p.runs:
        run.font.size = Pt(11)
        run.font.name = "Arial"

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 36
    p_cap.add_run(f"Πίνακας {table_num}: Εγκατεστημένοι αισθητήρες ανά τύπο").italic = True

    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(["Τύπος αισθητήρων", "Αριθμός αισθητήρων"]):
        cell = hdr_cells[i]
        cell.text = header
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(10)
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'B4C6E7')
        tcPr.append(shd)
    for label, count in [
        ("SenSpot™ Wireless 1D/3D Vibration", str(accel_count)),
        ("SenSpot™ Wireless Strain Gauge (Event Detection)", str(strain_count)),
        ("SeniMax™ Cellular Gateway", str(gw_count)),
    ] + ([("Αισθητήρας στάθμης υδάτων", str(wl_count))] if wl_count else []):
        row_cells = table.add_row().cells
        row_cells[0].text = label
        row_cells[1].text = count
        for cell in row_cells:
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Ensure table is before sectPr, add trailing paragraph so Word renders table
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(table._tbl)
    doc.add_paragraph()

    # Add page break after section
    add_page_break(doc)

    print(f"  [OK] Added data/devices section")


def add_influence_lines_section_to_docx(
    doc: Document,
    code_name: str = "",
    data: Dict[str, Any] | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
    source_influence_lines: list[InfluenceLine] | None = None,
) -> None:
    """Append section i.3 / 1.3 (Γραμμές επιρροής) at end of document body.

    For each influence line returned by the bridge API:
      - PlotCaption is inserted as normal text
      - Plot is downloaded and inserted as a centred image
      - ReportText is used as the caption, with the placeholder "Σχήμα Χ"
        replaced by the sequential figure number within this section.
    """

    p = doc.add_paragraph()
    p.style = "Heading 4"
    run = p.add_run(f"{bridge_number}.3 Γραμμές επιρροής")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    if source_influence_lines is not None:
        influence_lines = {
            index: {"Plot": item.plot, "PlotCaption": item.description, "ReportText": item.caption}
            for index, item in enumerate(source_influence_lines)
        }
    else:
        data = data or (fetch_bridge(code_name) if code_name else {})
        influence_lines = {}
        for region in data.get("regions", []):
            for bridge in region.get("bridges", []):
                if code_name and bridge.get("code_name") != code_name:
                    continue
                lines = bridge.get("influence_lines")
                if isinstance(lines, dict):
                    influence_lines.update(lines)

    if not influence_lines:
        message = ("Δεν υπάρχουν διαθέσιμες γραμμές επιρροής για τη συγκεκριμένη γέφυρα στην πηγή της αναφοράς."
                   if source_influence_lines is not None else
                   "Λόγω ιδιαιτερότητας του στατικού φορέα, κρίθηκε σκόπιμο να μην παρουσιαστούν Γραμμές Επιρροής για αυτή την γέφυρα.")
        doc.add_paragraph(message)
        print(f"  [OK] Added influence lines section (no data)")
        return

    def _clean_text(text: str) -> str:
        if not text:
            return ""
        text = text.replace("\r\n", " ").replace("\n", " ")
        text = text.strip().lstrip("\ufeff")
        return re.sub(r"\s+", " ", text).strip()

    figure_num = 0
    for line_key in sorted(influence_lines.keys()):
        line = influence_lines[line_key]
        if not isinstance(line, dict):
            continue

        plot_caption = _clean_text(line.get("PlotCaption", ""))
        plot_url = line.get("Plot", "")
        report_text = _clean_text(line.get("ReportText", ""))

        if plot_caption:
            p = doc.add_paragraph(plot_caption)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(6)
            for run in p.runs:
                run.font.size = Pt(10)
                run.font.name = "Arial"

        if plot_url is None:
            continue
        image_buf = str(plot_url) if isinstance(plot_url, Path) else (_download_image(plot_url) if plot_url else None)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if not (image_buf and _add_picture_safely(p.add_run(), image_buf, Inches(5.5))):
            p.add_run("[Η εικόνα δεν είναι διαθέσιμη]")

        if report_text:
            figure_num = _next_figure_number(counter, figure_num)
            caption_text = re.sub(
                r"Σχήμα\s+[ΧX]",
                f"Σχήμα {figure_num}",
                report_text,
                count=1,
            )
            caption = doc.add_paragraph()
            caption.style = "Caption"
            caption.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            caption.paragraph_format.space_before = Pt(0)
            caption.paragraph_format.space_after = Pt(6)
            run = caption.add_run(caption_text)
            run.italic = True
            run.font.size = Pt(10)
            run.font.name = "Arial"
            doc.add_paragraph()

        doc.add_paragraph()

    # Add page break after section
    add_page_break(doc)

    print(f"  [OK] Added influence lines section")


def add_battery_section_to_docx(
    doc: Document,
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
    precomputed: dict | None = None,
    pilot_finish: str = "",
) -> None:
    """Append section 1.4.2 (battery status table) at end of document body."""
    from datetime import datetime

    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.4.{counter.next_status_section() if counter else 2} Σύνοψη κατάστασης μπαταρίας")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 50
    p_cap.add_run(f"Πίνακας {table_num}: Κατάσταση και τελευταίες μετρήσεις μπαταρίας").italic = True

    # Create table with header row
    headers = ["Αισθητήρας", "Site", "Ώρα", "Μπαταρία (V)", "Status", "Σχόλια"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = hdr_cells[i]
        cell.text = header
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(10)
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'B4C6E7')
        tcPr.append(shd)

    # Add row for each sensor with battery data
    if sensors:
        print(f"     DEBUG battery section: processing {len(sensors)} sensors")
        battery_results = _batch_check_sensors(sensors, check_battery, precomputed=precomputed)
        for sensor in sensors:
            device_id = sensor.get("device_id", "")
            # Try multiple fields for sensor name from bridge API
            sensor_name = (sensor.get("Code_name", "") or 
                          sensor.get("name", "") or 
                          sensor.get("sensor_name", "") or
                          sensor.get("sensor_code", "") or
                          sensor.get("device_id", ""))
            site_id = sensor.get("site_id", "")
            print(f"     DEBUG sensor: device_id={device_id}, name={sensor_name}, site_id={site_id}")

            if device_id:
                result = battery_results.get(device_id, {})
                if result.get("ok") and result.get("metrics", {}).get("Battery Voltage"):
                    voltage = result.get("metrics", {}).get("Battery Voltage", "")
                    status = "ΚΑΛΗ"
                    _explain = result.get("explain", "")
                    _upper_words = re.findall(r'\b[Α-ΩΆΈΉΊΌΎΏΪΫ]{2,}\b', _explain)
                    comments = " ".join(_upper_words) if _upper_words else _explain
                    latest_time = result.get("latest_time", "")
                elif result.get("ok"):
                    voltage = "—"
                    status = "ΚΑΛΗ"
                    comments = "Η μπαταρία είναι εντός ορίων (χωρίς ακριβή τιμή)"
                    latest_time = result.get("latest_time", "")
                elif _checked_bad(result):
                    voltage = result.get("metrics", {}).get("Battery Voltage") or "—"
                    status = "ΑΔΥΝΑΜΗ"
                    comments = _explain_words(result)
                    latest_time = result.get("latest_time", "")
                elif _checked_unknown(result):
                    voltage = result.get("metrics", {}).get("Battery Voltage") or "—"
                    status = "N/A"
                    comments = result.get("reason") or _check_failure_text(result)
                    latest_time = result.get("latest_time", "")
                else:
                    voltage = "—"
                    status = "N/A"
                    comments = _check_failure_text(result)
                    latest_time = ""
            else:
                voltage = ""
                status = "N/A"
                comments = "Δεν υπάρχει device_id"
                latest_time = ""

            latest_time = _format_measurement_time(latest_time)

            # Fallback to device_id if sensor_name is still empty
            if not sensor_name:
                sensor_name = device_id

            row_cells = table.add_row().cells
            row_cells[0].text = shorten_sensor_name(sensor_name)
            row_cells[1].text = site_id
            row_cells[2].text = latest_time
            # Ensure voltage is rounded to 3 decimals (in case checker didn't apply rounding)
            if voltage and isinstance(voltage, (int, float)):
                voltage = f"{float(voltage):.3f}"
            row_cells[3].text = str(voltage) if voltage else ""
            row_cells[4].text = status
            row_cells[5].text = comments

            for cell in row_cells:
                for para in cell.paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Ensure table is before sectPr, add trailing paragraph
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(table._tbl)
    # The check reads the battery as it is today, not as it was in the period.
    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    note_run = note.add_run("Οι τιμές του πίνακα αφορούν την ημερομηνία σύνταξης της αναφοράς "
                            "και όχι την περίοδο της Πιλοτικής Λειτουργίας.")
    note_run.italic = True
    note_run.font.size = Pt(10)

    _fix_all_table_columns(table)
    
    # Add page break after section
    add_page_break(doc)
    
    print(f"  [OK] Added battery section")


def add_signal_section_to_docx(
    doc: Document,
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
    pilot_finish: str = "",
) -> None:
    """Append section 1.4.3 (RSSI signal table) at end of document body."""
    from datetime import datetime

    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.4.{counter.next_status_section() if counter else 3} Ποιότητα σήματος")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 51
    p_cap.add_run(f"Πίνακας {table_num}: Τελευταία μέτρηση RSSI ανά συσκευή").italic = True

    # Create table with header row
    headers = ["Αισθητήρας", "Site", "Ώρα", "RSSI (dBm)", "Status", "Notes"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = hdr_cells[i]
        cell.text = header
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(10)
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'B4C6E7')
        tcPr.append(shd)

    # Add row for each sensor with RSSI data
    if sensors:
        print(f"     DEBUG signal section: processing {len(sensors)} sensors")
        signal_results = _batch_check_sensors(sensors, check_signal)
        for sensor in sensors:
            device_id = sensor.get("device_id", "")
            # Try multiple fields for sensor name from bridge API
            sensor_name = (sensor.get("Code_name", "") or 
                           sensor.get("name", "") or 
                           sensor.get("sensor_name", "") or
                           sensor.get("sensor_code", "") or
                           sensor.get("device_id", ""))
            site_id = sensor.get("site_id", "")
            print(f"     DEBUG sensor: device_id={device_id}, name={sensor_name}, site_id={site_id}")

            if device_id:
                result = signal_results.get(device_id, {})
                if result.get("ok"):
                    rssi = result.get("metrics", {}).get("RSSI", "")
                    status = "Καλό"
                    _explain = result.get("explain", "")
                    _upper_words = re.findall(r'\b[Α-ΩΆΈΉΊΌΎΏΪΫ]{2,}\b', _explain)
                    comments = " ".join(_upper_words) if _upper_words else _explain
                    latest_time = result.get("latest_time", "")
                elif _checked_bad(result):
                    rssi = result.get("metrics", {}).get("RSSI", "")
                    status = "Κακό"
                    comments = _explain_words(result)
                    latest_time = result.get("latest_time", "")
                elif _checked_unknown(result):
                    rssi = result.get("metrics", {}).get("RSSI", "")
                    status = "N/A"
                    comments = result.get("reason") or _check_failure_text(result)
                    latest_time = result.get("latest_time", "")
                else:
                    rssi = ""
                    status = "N/A"
                    comments = _check_failure_text(result)
                    latest_time = ""
            else:
                rssi = ""
                status = "N/A"
                comments = "Δεν υπάρχει device_id"
                latest_time = ""

            # Use pilot finish date if no specific timestamp available
            if not latest_time:
                latest_time = pilot_finish or datetime.now().strftime("%d/%m/%Y")

            # Fallback to device_id if sensor_name is still empty
            if not sensor_name:
                sensor_name = device_id

            row_cells = table.add_row().cells
            row_cells[0].text = shorten_sensor_name(sensor_name)
            row_cells[1].text = site_id
            row_cells[2].text = latest_time
            # Ensure rssi is rounded to 3 decimals
            if rssi and isinstance(rssi, (int, float)):
                rssi = f"{float(rssi):.3f}"
            row_cells[3].text = str(rssi) if rssi else ""
            row_cells[4].text = status
            row_cells[5].text = comments

            for cell in row_cells:
                for para in cell.paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Ensure table is before sectPr, add trailing paragraph
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(table._tbl)
    doc.add_paragraph()

    _fix_all_table_columns(table)
    
    # Add page break after section
    add_page_break(doc)
    
    print(f"  [OK] Added signal section")


def add_strain_section_to_docx(
    doc: Document,
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
    strain_14h: dict | None = None,
    precomputed: dict | None = None,
    pilot_finish: str = "",
    fetch_failed: list | None = None,
) -> None:
    """Append section 1.4.4 (strain quality table) at end of document body.
    Only processes sensors with type 'strain' (SG sensors).

    If strain_14h is provided (the cleaned strain series, not compensated),
    uses the 14:00 pilot-end-day values instead of calling check_strain API.
    """
    from datetime import datetime


    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.4.{counter.next_status_section() if counter else 4} Ποιότητα μετρήσεων παραμόρφωσης")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 52
    p_cap.add_run(f"Πίνακας {table_num}: Τελευταίες τιμές παραμόρφωσης και δείκτες ποιότητας").italic = True

    # Create table with header row
    headers = ["Αισθητήρας", "Site", "Ώρα", "Τελευταία μέτρηση (με)", "Status", "Σχόλια"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = hdr_cells[i]
        cell.text = header
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(10)
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'B4C6E7')
        tcPr.append(shd)

    # Filter for strain sensors (SG sensors) and add row for each
    strain_sensors = [s for s in sensors if "strain" in (s.get("type") or "").lower()] if sensors else []
    
    if strain_sensors:
        print(f"     DEBUG strain section: processing {len(strain_sensors)} strain sensors")
        use_14h = strain_14h is not None and len(strain_14h) > 0
        if not use_14h:
            strain_results = _batch_check_sensors(strain_sensors, check_strain, precomputed=precomputed)
        for sensor in strain_sensors:
            device_id = sensor.get("device_id", "")
            # Try multiple fields for sensor name from bridge API
            sensor_name = (sensor.get("Code_name", "") or 
                           sensor.get("name", "") or 
                           sensor.get("sensor_name", "") or
                           sensor.get("sensor_code", "") or
                           sensor.get("device_id", ""))
            site_id = sensor.get("site_id", "")

            if device_id:
                if use_14h and sensor_name in strain_14h:
                    v14 = strain_14h[sensor_name]
                    strain_value = v14.get("strain", "")
                    latest_time = v14.get("timestamp", "")
                    # As for the accelerometers: a sample, not an assessment
                    # (it used to say «Καλή», even with no value: ΗΠΕ_001_ΑΡΑ SG-03).
                    # User's decision of 24/12/2026: the status says whether the
                    # sensor has a measurement on the last day («Καλή») or not
                    # («—»). It is a check that a measurement exists, nothing
                    # more. The rows said «N/A … δεν έγινε αξιολόγηση
                    # ποιότητας» from 08/12/2026 until then.
                    if str(strain_value).strip() in ("", "nan", "None"):
                        status = "—"
                        comments = "Δεν υπάρχει τιμή κοντά στις 14:00 της τελευταίας ημέρας"
                    else:
                        status = "Καλή"
                        # The value is the cleaned strain, not the compensated
                        # series (sensor_data: s_df, not comp_resp).
                        comments = ("Μέτρηση κοντά στις 14:00 της τελευταίας ημέρας "
                                    "(χωρίς αντιστάθμιση θερμοκρασίας)")
                elif use_14h:
                    # Values come from the fetched series and this sensor has none:
                    # say whether its fetch failed or the series is simply empty.
                    strain_value = ""
                    status = "—"
                    latest_time = ""
                    if sensor_name in (fetch_failed or []):
                        comments = "Η λήψη δεδομένων από τον διακομιστή απέτυχε"
                    else:
                        comments = "Δεν υπάρχει μέτρηση την τελευταία ημέρα της περιόδου"
                else:
                    result = strain_results.get(device_id, {})
                    if result.get("ok"):
                        strain_value = result.get("metrics", {}).get("Strain", "")
                        status = "Καλή"
                        _explain = result.get("explain", "")
                        _upper_words = re.findall(r'\b[Α-ΩΆΈΉΊΌΎΏΪΫ]{2,}\b', _explain)
                        comments = " ".join(_upper_words) if _upper_words else _explain
                        latest_time = result.get("latest_time", "")
                    elif _checked_bad(result):
                        strain_value = result.get("metrics", {}).get("Strain", "")
                        status = "Κακή"
                        comments = _explain_words(result)
                        latest_time = result.get("latest_time", "")
                    elif _checked_unknown(result):
                        strain_value = result.get("metrics", {}).get("Strain", "")
                        status = "N/A"
                        comments = result.get("reason") or _check_failure_text(result)
                        latest_time = result.get("latest_time", "")
                    else:
                        strain_value = ""
                        status = "N/A"
                        comments = _check_failure_text(result)
                        latest_time = ""
            else:
                strain_value = ""
                status = "N/A"
                comments = "Δεν υπάρχει device_id"
                latest_time = ""

            latest_time = _format_measurement_time(latest_time)

            # Fallback to device_id if sensor_name is still empty
            if not sensor_name:
                sensor_name = device_id

            row_cells = table.add_row().cells
            row_cells[0].text = shorten_sensor_name(sensor_name)
            row_cells[1].text = site_id
            row_cells[2].text = latest_time
            # Ensure strain values are rounded to 3 decimals (handle both string and numeric)
            # A reading of exactly 0 is a value, not a blank (ΗΠΕ_001_ΑΡΑ SG-03,
            # 21/06/2026: 0.000 με, shown empty before 08/12/2026).
            has_value = strain_value is not None and str(strain_value).strip() not in ("", "nan", "None")
            try:
                if has_value:
                    strain_value = f"{float(strain_value):.3f}"
            except (ValueError, TypeError):
                pass
            row_cells[3].text = str(strain_value) if has_value else ""
            row_cells[4].text = status
            row_cells[5].text = comments

            for cell in row_cells:
                for para in cell.paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Ensure table is before sectPr, add trailing paragraph
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(table._tbl)
    doc.add_paragraph()

    _fix_all_table_columns(table)
    
    # Add page break after section
    add_page_break(doc)
    
    print(f"  [OK] Added strain section")


def add_hpa_section_to_docx(
    doc: Document,
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
    hpa_14h: dict | None = None,
    precomputed: dict | None = None,
    pilot_finish: str = "",
    fetch_failed: list | None = None,
) -> None:
    """Append section 1.4.5 (HPA/accelerometer quality table) at end of document body.
    Only processes sensors with type 'Accelerometer' (AC sensors).

    If hpa_14h is provided (from accel highrate chart generation),
    uses the 14:00 pilot-end-day values instead of calling check_hpa API.
    """
    from datetime import datetime


    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.4.{counter.next_status_section() if counter else 5} Ποιότητα μετρήσεων επιτάχυνσης")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 53
    p_cap.add_run(f"Πίνακας {table_num}: Τελευταίες μετρήσεις και κατάσταση επιταχυνσιογράφου [mg(1/1000g)]").italic = True

    # Create table with header row
    headers = ["Αισθητήρας", "Site", "Ώρα", "Τελευταία μέτρηση", "Status", "Σχόλια"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = hdr_cells[i]
        cell.text = header
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(10)
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'B4C6E7')
        tcPr.append(shd)

    # Filter for accelerometer sensors (AC sensors) and add row for each
    accel_sensors = [s for s in sensors if (s.get("type") or "").lower() in ("accelerometer", "accel", "vibration")] if sensors else []
    
    if accel_sensors:
        print(f"     DEBUG HPA section: processing {len(accel_sensors)} accelerometer sensors")
        use_14h = hpa_14h is not None and len(hpa_14h) > 0
        if not use_14h:
            hpa_results = _batch_check_sensors(accel_sensors, check_hpa, precomputed=precomputed)
        for sensor in accel_sensors:
            device_id = sensor.get("device_id", "")
            # Try multiple fields for sensor name from bridge API
            sensor_name = (sensor.get("Code_name", "") or 
                           sensor.get("name", "") or 
                           sensor.get("sensor_name", "") or
                           sensor.get("sensor_code", "") or
                           sensor.get("device_id", ""))
            site_id = sensor.get("site_id", "")

            if device_id:
                if use_14h and sensor_name in hpa_14h:
                    v14 = hpa_14h[sensor_name]
                    hpa_value = v14.get("hpa", "")
                    latest_time = v14.get("timestamp", "")
                    # Nothing assessed this value: it is the raw sample nearest
                    # 14:00. It used to be labelled «Καλή» regardless, even when
                    # empty (Globiled's fix of 03/11/2026, ported 08/12/2026).
                    # «Καλή» = a measurement exists on the last day, «—» = none
                    # (user's decision of 24/12/2026; see the strain table).
                    if str(hpa_value).strip() in ("", "nan", "None"):
                        status = "—"
                        comments = "Δεν υπάρχει τιμή κοντά στις 14:00 της τελευταίας ημέρας"
                    else:
                        status = "Καλή"
                        comments = "Μέτρηση κοντά στις 14:00 της τελευταίας ημέρας"
                elif use_14h:
                    # Values come from the fetched series and this sensor has none:
                    # say whether its fetch failed or the series is simply empty.
                    hpa_value = ""
                    status = "—"
                    latest_time = ""
                    if sensor_name in (fetch_failed or []):
                        comments = "Η λήψη δεδομένων από τον διακομιστή απέτυχε"
                    else:
                        comments = "Δεν υπάρχει μέτρηση την τελευταία ημέρα της περιόδου"
                else:
                    result = hpa_results.get(device_id, {})
                    if result.get("ok"):
                        hpa_value = result.get("metrics", {}).get("HPA", "")
                        status = "Καλή"
                        _explain = result.get("explain", "")
                        _upper_words = re.findall(r'\b[Α-ΩΆΈΉΊΌΎΏΪΫ]{2,}\b', _explain)
                        comments = " ".join(_upper_words) if _upper_words else _explain
                        latest_time = result.get("latest_time", "")
                    elif _checked_bad(result):
                        hpa_value = result.get("metrics", {}).get("HPA", "")
                        status = "Κακή"
                        comments = _explain_words(result)
                        latest_time = result.get("latest_time", "")
                    elif _checked_unknown(result):
                        hpa_value = result.get("metrics", {}).get("HPA", "")
                        status = "N/A"
                        comments = result.get("reason") or _check_failure_text(result)
                        latest_time = result.get("latest_time", "")
                    else:
                        hpa_value = ""
                        status = "N/A"
                        comments = _check_failure_text(result)
                        latest_time = ""
            else:
                hpa_value = ""
                status = "N/A"
                comments = "Δεν υπάρχει device_id"
                latest_time = ""

            latest_time = _format_measurement_time(latest_time)

            # Fallback to device_id if sensor_name is still empty
            if not sensor_name:
                sensor_name = device_id

            row_cells = table.add_row().cells
            row_cells[0].text = shorten_sensor_name(sensor_name)
            row_cells[1].text = site_id
            row_cells[2].text = latest_time
            # Ensure hpa is rounded to 3 decimals
            if hpa_value and isinstance(hpa_value, (int, float)):
                hpa_value = f"{float(hpa_value):.3f}"
            row_cells[3].text = str(hpa_value) if hpa_value else ""
            row_cells[4].text = status
            row_cells[5].text = comments

            for cell in row_cells:
                for para in cell.paragraphs:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Ensure table is before sectPr, add trailing paragraph
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(table._tbl)
    doc.add_paragraph()

    _fix_all_table_columns(table)
    
    # Add page break after section
    add_page_break(doc)
    
    print(f"  [OK] Added HPA section")


def add_charge_section_to_docx(
    doc: Document,
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
    precomputed: dict | None = None,
    pilot_finish: str = "",
) -> None:
    """Append section 1.4.6 (charge status table) at end of document body.
    Only processes sensors with type 'gateway' (GW sensors).
    Skips section if no gateway sensors exist.
    """
    from datetime import datetime

    # Filter for gateway sensors (GW sensors)
    gateway_sensors = [s for s in sensors if is_gateway(s)] if sensors else []
    
    if not gateway_sensors:
        print(f"     ! No gateway sensors found, skipping charge section")
        return


    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.4.{counter.next_status_section() if counter else 6} Σύνοψη ρεύματος φόρτισης")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 54
    p_cap.add_run(f"Πίνακας {table_num}: Τελευταίες μετρήσεις φόρτισης για επαναφορτιζόμενες συσκευές").italic = True

    # Create table with header row
    headers = ["Αισθητήρας", "Site", "Ώρα", "Ρεύμα φόρτισης (mA)", "Status", "Notes"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = hdr_cells[i]
        cell.text = header
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(10)
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'B4C6E7')
        tcPr.append(shd)

    # Add row for each gateway sensor
    print(f"     DEBUG charge section: processing {len(gateway_sensors)} gateway sensors")
    charge_results = _batch_check_sensors(gateway_sensors, check_charge, precomputed=precomputed)
    for sensor in gateway_sensors:
        device_id = sensor.get("device_id", "")
        # Try multiple fields for sensor name from bridge API
        sensor_name = (sensor.get("Code_name", "") or 
                       sensor.get("name", "") or 
                       sensor.get("sensor_name", "") or
                       sensor.get("sensor_code", "") or
                       sensor.get("device_id", ""))
        site_id = sensor.get("site_id", "")
        print(f"     DEBUG charge sensor: device_id={device_id}, name={sensor_name}, site_id={site_id}, type={sensor.get('type')}")

        if device_id:
            result = charge_results.get(device_id, {})
            if result.get("ok"):
                charge_value = result.get("metrics", {}).get("Charge", "")
                status = "Καλή"
                _explain = result.get("explain", "")
                _upper_words = re.findall(r'\b[Α-ΩΆΈΉΊΌΎΏΪΫ]{2,}\b', _explain)
                comments = " ".join(_upper_words) if _upper_words else _explain
                latest_time = result.get("latest_time", "")
            elif _checked_bad(result):
                charge_value = result.get("metrics", {}).get("Charge", "")
                status = "Κακή"
                comments = _explain_words(result)
                latest_time = result.get("latest_time", "")
            elif _checked_unknown(result):
                charge_value = result.get("metrics", {}).get("Charge", "")
                status = "N/A"
                comments = result.get("reason") or _check_failure_text(result)
                latest_time = result.get("latest_time", "")
            else:
                charge_value = ""
                status = "N/A"
                comments = _check_failure_text(result)
                latest_time = ""
        else:
            charge_value = ""
            status = "N/A"
            comments = "Δεν υπάρχει device_id"
            latest_time = ""

        latest_time = _format_measurement_time(latest_time)

        # Fallback to device_id if sensor_name is still empty
        if not sensor_name:
            sensor_name = device_id

        row_cells = table.add_row().cells
        row_cells[0].text = shorten_sensor_name(sensor_name)
        row_cells[1].text = site_id
        row_cells[2].text = latest_time
        # Ensure charge is rounded to 3 decimals
        if charge_value and isinstance(charge_value, (int, float)):
            charge_value = f"{float(charge_value):.3f}"
        row_cells[3].text = str(charge_value) if charge_value else ""
        row_cells[4].text = status
        row_cells[5].text = comments

        for cell in row_cells:
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Ensure table is before sectPr, add trailing paragraph
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(table._tbl)
    doc.add_paragraph()

    _fix_all_table_columns(table)
    
    # Add page break after section
    add_page_break(doc)
    
    print(f"  [OK] Added charge section")


def add_wls_section_to_docx(
    doc: Document,
    sensors: list | None = None,
    counter: Counter | None = None,
    bridge_number: int = 1,
    precomputed: dict | None = None,
    pilot_finish: str = "",
) -> None:
    """Append section 1.4.7 (water level sensor table) at end of document body.
    Only processes sensors with type 'waterlevel' (WL sensors).
    Skips section if no waterlevel sensors exist.
    """
    from datetime import datetime

    # Filter for waterlevel sensors (WL sensors)
    wls_sensors = [s for s in sensors if (s.get("type") or "").lower() == "waterlevel"] if sensors else []
    
    if not wls_sensors:
        print(f"     ! No waterlevel sensors found, skipping WLS section")
        return


    p = doc.add_paragraph()
    p.style = "Heading 5"
    run = p.add_run(f"{bridge_number}.4.{counter.next_status_section() if counter else 7} Αισθητήρες στάθμης υδάτων")
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    p_cap = doc.add_paragraph()
    p_cap.style = "Caption"
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    table_num = counter.next_table() if counter else 55
    p_cap.add_run(f"Πίνακας {table_num}: Τελευταίες μετρήσεις στάθμης υδάτων").italic = True

    # Create table with header row
    headers = ["Αισθητήρας", "Site", "Ώρα", "Στάθμη ύδατος", "Τελευταία μέτρηση", "Status", "Σχόλια"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        cell = hdr_cells[i]
        cell.text = header
        for para in cell.paragraphs:
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in para.runs:
                run.font.bold = True
                run.font.size = Pt(10)
        tcPr = cell._element.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:fill'), 'B4C6E7')
        tcPr.append(shd)

    # Add row for each waterlevel sensor
    print(f"     DEBUG WLS section: processing {len(wls_sensors)} waterlevel sensors")
    wls_results = _batch_check_sensors(wls_sensors, check_wls, precomputed=precomputed)
    for sensor in wls_sensors:
        device_id = sensor.get("device_id", "")
        # Try multiple fields for sensor name from bridge API
        sensor_name = (sensor.get("Code_name", "") or 
                       sensor.get("name", "") or 
                       sensor.get("sensor_name", "") or
                       sensor.get("sensor_code", "") or
                       sensor.get("device_id", ""))
        site_id = sensor.get("site_id", "")
        print(f"     DEBUG WLS sensor: device_id={device_id}, name={sensor_name}, site_id={site_id}, type={sensor.get('type')}")

        if device_id:
            result = wls_results.get(device_id, {})
            if result.get("ok"):
                water_level = result.get("metrics", {}).get("Water Level", "")
                latest = result.get("metrics", {}).get("Latest", "")
                status = "Καλή"
                _explain = result.get("explain", "")
                _upper_words = re.findall(r'\b[Α-ΩΆΈΉΊΌΎΏΪΫ]{2,}\b', _explain)
                comments = " ".join(_upper_words) if _upper_words else _explain
                latest_time = result.get("latest_time", "")
            elif _checked_bad(result):
                water_level = result.get("metrics", {}).get("Water Level", "")
                latest = result.get("metrics", {}).get("Latest", "")
                status = "Κακή"
                comments = _explain_words(result)
                latest_time = result.get("latest_time", "")
            elif _checked_unknown(result):
                water_level = result.get("metrics", {}).get("Water Level", "")
                latest = result.get("metrics", {}).get("Latest", "")
                status = "N/A"
                comments = result.get("reason") or _check_failure_text(result)
                latest_time = result.get("latest_time", "")
            else:
                water_level = ""
                latest = ""
                status = "N/A"
                comments = _check_failure_text(result)
                latest_time = ""
        else:
            water_level = ""
            latest = ""
            status = "N/A"
            comments = "Δεν υπάρχει device_id"
            latest_time = ""

        latest_time = _format_measurement_time(latest_time)

        # Fallback to device_id if sensor_name is still empty
        if not sensor_name:
            sensor_name = device_id

        row_cells = table.add_row().cells
        row_cells[0].text = shorten_sensor_name(sensor_name)
        row_cells[1].text = site_id
        row_cells[2].text = latest_time
        # Ensure water_level and latest are rounded to 3 decimals
        if water_level and isinstance(water_level, (int, float)):
            water_level = f"{float(water_level):.3f}"
        if latest and isinstance(latest, (int, float)):
            latest = f"{float(latest):.3f}"
        row_cells[3].text = str(water_level) if water_level else ""
        row_cells[4].text = str(latest) if latest else ""
        row_cells[5].text = status
        row_cells[6].text = comments

        for cell in row_cells:
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Ensure table is before sectPr, add trailing paragraph
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(table._tbl)
    doc.add_paragraph()

    _fix_all_table_columns(table)
    
    # Add page break after section
    add_page_break(doc)
    
    print(f"  [OK] Added WLS section")



def _apply_rms_args(args) -> None:
    """Hand the --rms-* flags to rms_event_detection.configure(), then print
    the active values once so the run log records what detected the events."""
    import rms_event_detection
    mapping = {"rms_window": "rms_window_seconds", "rms_noise": "noise_threshold",
               "rms_std_mult": "threshold_std_mult", "rms_min_duration": "min_duration_seconds",
               "rms_min_amplitude": "min_amplitude", "rms_max_duration": "max_duration_seconds",
               "rms_candidates": "n"}
    overrides = {name: getattr(args, flag) for flag, name in mapping.items()
                 if getattr(args, flag, None) is not None}
    if overrides:
        rms_event_detection.configure(**overrides)
    print(rms_event_detection.describe())

def cli_main() -> None:
    ap = argparse.ArgumentParser(description="Generate bridge reports from API + Excel.")
    ap.add_argument("--excel", required=False, default=None, type=Path, help="Path to .xlsx with code_names.")
    ap.add_argument("--template", required=True, type=Path, help="Path to .docx template.")
    ap.add_argument("--out", type=Path, default=Path("output"), help="Output directory.")
    ap.add_argument("--column", default="1",
                    help="Column containing code_name (1-based index or letter). Default: 1")
    ap.add_argument("--sheet", default=None, help="Worksheet name. Default: active sheet.")
    ap.add_argument("--no-header", action="store_true",
                    help="Set if the first row is data (no header row).")
    ap.add_argument("--dump-tags", action="store_true",
                    help="Also write a .tags.json file per bridge for debugging.")
    ap.add_argument("--api-code-name", default=None,
                    help="Fetch site IDs from bridge API instead of Excel (e.g. ΚΜΑ_006_Α07).")
    rms = ap.add_argument_group(
        "RMS event detection",
        "Parameters of the GUI's «Detect events» method used for the acceleration "
        "events (see rms_event_detection.py). Defaults are the GUI's; the same names "
        "can be set as environment variables RMS_*.")
    rms.add_argument("--rms-window", type=float, metavar="SEC", help="RMS envelope window (default 0.5 s)")
    rms.add_argument("--rms-noise", type=float, metavar="MG", help="|a| below this is zeroed (default 1 mg)")
    rms.add_argument("--rms-std-mult", type=float, metavar="K", help="threshold = mean + K·sd (default 1.5)")
    rms.add_argument("--rms-min-duration", metavar="SEC", help="shortest event kept (default 1 s; 'none' = 10 samples)")
    rms.add_argument("--rms-min-amplitude", type=float, metavar="MG", help="smallest peak kept (default 5 mg; 0 disables)")
    rms.add_argument("--rms-max-duration", type=float, metavar="SEC", help="longest event kept (default 60 s; 0 disables)")
    rms.add_argument("--rms-candidates", type=int, metavar="N", help="over-detection cap (default 60)")
    add_source_argument(ap)
    args = ap.parse_args()
    os.environ["PILOT_MEASUREMENT_SOURCE"] = args.measurement_source
    _apply_rms_args(args)


    column: str | int = int(args.column) if args.column.isdigit() else args.column
    process(
        excel=args.excel,
        template=args.template,
        out_dir=args.out,
        column=column,
        sheet=args.sheet,
        skip_header=not args.no_header,
        dump_tags=args.dump_tags,
        api_code_name=args.api_code_name,
    )


# ---------------------------------------------------------------------------
# Multi-bridge report generator
# ---------------------------------------------------------------------------
def read_bridges_txt(txt_path: Path) -> list[str]:
    """Read one code_name per line from a .txt file, skip empty lines and comments."""
    lines = txt_path.read_text(encoding="utf-8-sig").splitlines()
    return [l.strip().rstrip(".") for l in lines if l.strip() and not l.strip().startswith("#")]


def _copy_image_part(target_doc: Document, source_part, r_id: str) -> str:
    """Copy an image part from source to target document and return the new rId."""
    import io
    image_stream = io.BytesIO(source_part._blob)
    new_part = target_doc.part.package.get_or_add_image_part(image_stream)
    new_rid = target_doc.part.relate_to(new_part, docx.opc.constants.RELATIONSHIP_TYPE.IMAGE)
    return new_rid


def _copy_styles_from_source(target: Document, source: Document) -> None:
    """Copy paragraph styles from source to target that don't already exist.

    Ensures appended paragraphs referencing Heading 4/5/etc. styles are still
    recognized as headings in the merged document.
    """
    target_styles = target.styles
    target_styles_el = target_styles._element
    existing_ids = {style.style_id for style in target_styles}
    existing_names = {style.name for style in target_styles}

    for style in source.styles:
        if style.type != 1:  # only paragraph styles
            continue
        if style.style_id in existing_ids or style.name in existing_names:
            continue
        # Copy the style element to the target styles part
        new_style_el = copy.deepcopy(style.element)
        target_styles_el.append(new_style_el)
        existing_ids.add(style.style_id)
        existing_names.add(style.name)


def append_docx_to(target: Document, source: Document) -> None:
    """Append all body elements from source into target document.

    Copies embedded image parts and updates relationship IDs so images are not broken.
    """
    # Build map of source part rIds -> target rIds for all relationship types
    source_rid_map: dict[str, str] = {}
    for rel in source.part.rels.values():
        if rel.reltype == docx.opc.constants.RELATIONSHIP_TYPE.IMAGE:
            source_part = source.part.related_parts[rel.rId]
            target_rid = _copy_image_part(target, source_part, rel.rId)
            source_rid_map[rel.rId] = target_rid
        elif rel.reltype == docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK:
            # Copy external hyperlink relationship
            target_rid = target.part.relate_to(
                rel.target_ref, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True
            )
            source_rid_map[rel.rId] = target_rid

    # Copy body elements, updating relationship references
    for element in source.element.body:
        if element.tag.endswith('}sectPr'):
            continue
        new_element = copy.deepcopy(element)
        # Update all blip embed references to point to new image parts
        NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
        for blip in new_element.findall(f".//{{{NS_A}}}blip"):
            embed = blip.get(qn("r:embed"))
            if embed and embed in source_rid_map:
                blip.set(qn("r:embed"), source_rid_map[embed])
        # Update all hyperlink references
        for link in new_element.findall(f".//{qn('w:hlink')}"):
            rel = link.get(qn("r:id"))
            if rel and rel in source_rid_map:
                link.set(qn("r:id"), source_rid_map[rel])
        target.element.body.append(new_element)


def add_page_break(doc: Document) -> None:
    p = OxmlElement('w:p')
    r = OxmlElement('w:r')
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    r.append(br)
    p.append(r)
    body = doc.element.body
    sect_pr = body.find(qn('w:sectPr'))
    if sect_pr is not None:
        sect_pr.addprevious(p)
    else:
        body.append(p)


def generate_report(
    bridges_txt: Path,
    bridge_template: Path,
    main_report: Path | None,
    out_path: Path | None,
    region_name: str = "",
    start_date: str = "",
    end_date: str = "",
) -> bool:
    """Read code_names from bridges_txt, fetch API data, render per-bridge sections
    from bridge_template, and insert them into main_report under the section
    'Αναλυτική παρουσίαση αποτελεσμάτων ανά γέφυρα'.

    Returns False only when no bridge has a report (main() then exits 2).
    The rules are region_report's: one bridge at a time, a bridge the
    server gave up on is retried after the others (run_with_deferral), and
    a bridge still without a report is left out of the combined report and
    named in the log ([INCOMPLETE]) -- it does not hold back the others
    (the user's rule, 08/12/2026). The four bridges that used to run in
    parallel shared the process-wide download-failure counter, so one
    bridge's failure withheld the others; a missing bridge was not named.

    Args:
        bridges_txt: path to .txt file with one code_name per line
        bridge_template: path to per-bridge .docx template with {placeholders}
        main_report: path to main .docx report
        out_path: output .docx path
        region_name: replaces {REGION_NAME} in all documents
        start_date: replaces {START_DATE}
        end_date: replaces {END_DATE}
    """
    code_names = read_bridges_txt(bridges_txt)
    if not code_names:
        print("No code_names found in bridges.txt.")
        return False
    print(f"Found {len(code_names)} bridges: {code_names}")

    # Global tags that apply everywhere
    global_tags = {
        "REGION_NAME": region_name,
        "START_DATE": start_date,
        "END_DATE": end_date,
    }

    out_dir = out_path.parent if out_path else bridges_txt.parent / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    # Step 1: render and save one .docx per bridge using generate_bridge_docx,
    # one at a time (see the docstring).
    source_lines = stage_onedrive_influence_lines(code_names, out_dir)
    results: dict[int, Path] = {}

    def _one_bridge(job):
        idx, code_name = job
        before = gave_up_count()
        bp = generate_bridge_docx(
            code_name=code_name,
            template=bridge_template,
            out_dir=out_dir,
            extra_tags=global_tags,
            bridge_number=idx,
            source_influence_lines=source_lines[code_name],
        )
        if bp:
            results[idx] = Path(bp)
        elif gave_up_count() == before:
            raise RuntimeError("no document: data missing or a stage failed (see the log above)")

    _done, unavailable, errors = run_with_deferral(
        list(enumerate(code_names, start=1)), _one_bridge,
        describe=lambda job: job[1], log=lambda m: print(f"  {m}"))
    for (idx, code_name), exc in errors:
        print(f"  ! Bridge [{idx}] {code_name} failed: {exc}")
    for idx, code_name in unavailable:
        print(f"  ! Bridge [{idx}] {code_name}: server unavailable on the last retry")
    bridge_paths = [results[i] for i in sorted(results)]
    missing = [c for i, c in enumerate(code_names, start=1) if i not in results]

    print(f"\nPer-bridge files: {[str(p) for p in bridge_paths]}")

    if missing:
        print(f"\n[INCOMPLETE] no report for {', '.join(missing)}"
              + (f"; left out of {out_path.name}." if main_report is not None and out_path is not None
                 else ".")
              + " Run it again later for those.")
    if not bridge_paths:
        return False
    if main_report is None or out_path is None:
        return True

    # Step 2: open main report, apply global tags, append all bridge sections
    main_doc = Document(str(main_report))
    for paragraph in _iter_paragraphs(main_doc):
        _replace_in_paragraph(paragraph, global_tags)

    for bridge_path in bridge_paths:
        bridge_doc = Document(str(bridge_path))
        add_page_break(main_doc)
        _strip_trailing_logo(bridge_doc)
        _strip_trailing_page_breaks(bridge_doc)
        append_docx_to(main_doc, bridge_doc)

    add_ellada2_logo(main_doc)
    report_stamp.stamp(main_doc, "Pilot")
    save_docx_atomically(main_doc, out_path)
    try:
        _copy_to_pilot_reports_dir(out_path)
    except Exception as e:
        print(f"     ! Failed to copy combined report to pilot reports dir: {e}")
    print(f"Report saved:     {out_path}")
    return True


def main() -> None:
    ap = argparse.ArgumentParser(description="Generate merged bridge report from bridges.txt.")
    ap.add_argument("--bridges", required=True, type=Path, help="Path to bridges.txt (one code_name per line).")
    ap.add_argument("--template", required=True, type=Path, help="Path to per-bridge .docx template.")
    ap.add_argument("--report", required=False, default=None, type=Path, help="Path to main .docx report. If omitted, only per-bridge files are generated.")
    ap.add_argument("--out", type=Path, default=Path("output/report_final.docx"), help="Output .docx path.")
    ap.add_argument("--region", default="", help="Region name ({REGION_NAME}).")
    ap.add_argument("--start-date", default="", help="Start date ({START_DATE}).")
    ap.add_argument("--end-date", default="", help="End date ({END_DATE}).")
    add_source_argument(ap)
    args = ap.parse_args()
    os.environ["PILOT_MEASUREMENT_SOURCE"] = args.measurement_source

    complete = generate_report(
        bridges_txt=args.bridges,
        bridge_template=args.template,
        main_report=args.report,
        out_path=args.out if args.report else None,
        region_name=args.region,
        start_date=args.start_date,
        end_date=args.end_date,
    )
    if not complete:
        raise SystemExit(2)


if __name__ == "__main__":
    import sys
    if "--bridges" in sys.argv:
        main()
    else:
        cli_main()
