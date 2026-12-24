"""
Region report generator.

Fetches all bridges in a region (via API or bridges.txt), generates per-bridge
.docx reports (using main.py logic), then assembles them into a single region
report using region_template.docx.

Usage:
    # All bridges in a region via API:
    python region_report.py --region ΚΡ --template template.docx

    # Bridges from a .txt file:
    python region_report.py --bridges bridges.txt --template template.docx

    # With explicit output path:
    python region_report.py --region ΔΕ --template template.docx --out output/region_ΔΕ.docx
"""
from __future__ import annotations

import os as _bc_os
import sys as _bc_sys
_BC_DIR = _bc_os.path.normpath(_bc_os.path.join(_bc_os.path.dirname(_bc_os.path.abspath(__file__)), "bridge_common"))
if _BC_DIR not in _bc_sys.path:  # shared modules: see bridge_common/README.md
    _bc_sys.path.insert(0, _BC_DIR)
from resensys_hosts import BRIDGES_API_URL

import argparse
import re
import os
import shutil
import sys
from pathlib import Path
from typing import Dict, Optional

import requests
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.shared import qn
from docxcompose.composer import Composer

import cover_page
import report_preamble
import report_stamp                    # which code produced the report (docx properties)
import docx_pictures                  # pictures python-docx refuses, re-encoded (bridge_common)
from influence_lines import InfluenceLine, load_influence_lines, select_influence_lines, stage_onedrive_influence_lines
from pilot_measurements import add_source_argument, measurement_source


# ---------------------------------------------------------------------------
# Re-use all helpers from main.py
# ---------------------------------------------------------------------------
from main import (
    ELLADA2_LOGO_PATH,
    _copy_styles_from_source,
    _iter_paragraphs,
    _replace_in_paragraph,
    _set_doc_font,
    _strip_trailing_logo,
    add_page_break,
    add_ellada2_logo,
    generate_bridge_docx,
    read_bridges_txt,
    safe_filename,
)
from bridge_info import fetch_bridge
from pilot_measurements import pilot_dated_metadata

PLACEHOLDER_RE = re.compile(r"\{([A-Z0-9_]+)\}")

REGION_API_URL = BRIDGES_API_URL

# ---------------------------------------------------------------------------
# Logo mapping (from logos/logos.txt)
# ---------------------------------------------------------------------------
REGION_LOGO_MAP: Dict[str, str] = {
    "ΑΤΤΙΚΗ": "nuro",
    "ΚΡΗΤΗ": "terna",
    "ΔΥΤΙΚΗ ΕΛΛΑΔΑ": "ote",
    "ΘΕΣΣΑΛΙΑΣ": "nuro",
    "ΔΥΤΙΚΗ ΜΑΚΕΔΟΝΙΑ": "nuro",
    "ΝΟΤΙΟ ΑΙΓΑΙΟ": "nuro",
    "ΑΜΘ": "terna",
    "ΗΠΕΙΡΟΣ": "terna",
    "ΚΕΝΤΡΙΚΗ ΜΑΚΕΔΟΝΙΑ": "terna",
    "ΙΟΝΙΩΝ ΝΗΣΩΝ": "ote",
    "ΣΤΕΡΕΑ ΕΛΛΑΔΑ": "ote",
    "ΠΕΛΟΠΟΝΝΗΣΟΣ": "ote",
    "ΒΟΡΕΙΟΥ ΑΙΓΑΙΟΥ": "ote",
}

LOGO_FILENAME_MAP: Dict[str, str] = {
    "nuro": "nuro.png",
    "terna": "terna.png",
    "ote": "cosmote.png",
}

LOGOS_DIR = Path(__file__).parent / "logos"

REGIONAL_REPORTS_DIR = Path("C:/Users/fgkenas/Globiled/Marina Bagourdi - Μεταβλητές/Περιφερειακές Πιλοτικές Αναφορές")


def _get_logo_path(region_name_el: str | None) -> Optional[Path]:
    """Return path to logo image for a region, or None if not found."""
    if not region_name_el:
        return None
    # Normalise: strip accents-like characters and compare upper
    name_upper = region_name_el.upper().strip()
    for key, logo_key in REGION_LOGO_MAP.items():
        if key in name_upper or name_upper in key:
            filename = LOGO_FILENAME_MAP.get(logo_key)
            if filename:
                p = LOGOS_DIR / filename
                return p if p.exists() else None
    return None


# ---------------------------------------------------------------------------
# Fetch bridges from region API
# ---------------------------------------------------------------------------
def fetch_region_bridges(region_name: str, timeout: int = 30) -> tuple[list[str], dict]:
    """
    Call the bridges API with ?region_code=<region_code>.
    Returns (list_of_code_names, region_meta_dict).
    region_meta_dict has keys like region_name_el_report, etc.
    """
    import bridges_source                     # corrected database first (bridge_common)
    data = bridges_source.query(region_code=region_name)
    if data is None:
        resp = requests.get(REGION_API_URL, params={"region_code": region_name}, timeout=timeout)
        resp.raise_for_status()
        data = resp.json()

    code_names: list[str] = []
    region_meta: dict = {}

    # Expect structure: {"regions": [{"region_code": ..., "region_name_el_report": ..., "bridges": [...]}]}
    for region in data.get("regions", []):
        if not region_meta:
            region_meta = {
                "region_code": region.get("region_code", ""),
                "region_name": region.get("region_name", ""),
                "region_name_el": region.get("region_name_el", ""),
                "region_name_el_report": region.get("region_name_el_report", ""),
            }
        for bridge in region.get("bridges", []):
            cn = bridge.get("code_name") or bridge.get("bridge_info", {}).get("code_name", "")
            if cn:
                code_names.append(cn)

    return code_names, region_meta


# ---------------------------------------------------------------------------
# Collect pilot date range across all bridges
# ---------------------------------------------------------------------------
def _collect_date_range(code_names: list[str]) -> tuple[str, str]:
    """Return (min_start, max_finish) across all bridges."""
    starts, finishes = [], []
    for code_name in code_names:
        try:
            data = pilot_dated_metadata(code_name, fetch_bridge(code_name))
            for region in data.get("regions", []):
                for bridge in region.get("bridges", []):
                    for site in bridge.get("sites", []):
                        for sensor in site.get("sensors", []):
                            s = sensor.get("Pilot_Date_Start", "") or ""
                            f = sensor.get("Pilot_Date_Finish", "") or ""
                            if s:
                                starts.append(s)
                            if f:
                                finishes.append(f)
        except Exception:
            pass
    min_start = min(starts) if starts else ""
    max_finish = max(finishes) if finishes else ""
    return min_start, max_finish


# ---------------------------------------------------------------------------
# Table of contents insertion
# ---------------------------------------------------------------------------
def _insert_toc(doc: Document) -> None:
    """Replace the contents placeholder with an updateable Word TOC."""
    for para in doc.paragraphs:
        if "{CONTENTS}" not in para.text:
            continue
        para.clear()
        para.style = doc.styles["Normal"]
        start = OxmlElement("w:fldChar")
        start.set(qn("w:fldCharType"), "begin")
        start.set(qn("w:dirty"), "true")
        para.add_run()._r.append(start)
        instruction = OxmlElement("w:instrText")
        instruction.set(qn("xml:space"), "preserve")
        instruction.text = r' TOC \o "2-5" \h \z '
        para.add_run()._r.append(instruction)
        separator = OxmlElement("w:fldChar")
        separator.set(qn("w:fldCharType"), "separate")
        para.add_run()._r.append(separator)
        para.add_run("Περιεχόμενα — ενημερώστε το πεδίο στο Word (F9).")
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        para.add_run()._r.append(end)
        return
    print("  ! {CONTENTS} placeholder not found — skipping TOC")


# ---------------------------------------------------------------------------
# Logo replacement in region template
# ---------------------------------------------------------------------------
def _replace_logos_in_doc(doc: Document, logo_path: Path) -> None:
    """Replace {LOGO} text placeholders with the actual logo image."""
    if not logo_path.exists():
        print(f"  ! Logo file not found: {logo_path}")
        return

    replaced = 0
    for para in _iter_paragraphs(doc):
        full_text = "".join(r.text for r in para.runs)
        if "{LOGO}" not in full_text:
            continue
        # Clear the placeholder text and insert the image
        for r in para.runs:
            r.text = ""
        try:
            run = para.add_run()
            logo = docx_pictures.add_picture(run, logo_path)
            # Constrain height to max 3.33 cm, keep width proportional
            max_height = Cm(3.33)
            if logo.height > max_height:
                ratio = max_height / logo.height
                logo.height = max_height
                logo.width = int(logo.width * ratio)
            replaced += 1
            print(f"  [OK] Replaced {{LOGO}} placeholder {replaced} with {logo_path.name}")
        except Exception as exc:
            print(f"  ! Failed to insert logo image: {exc}")

    if replaced == 0:
        print(f"  ! No {{LOGO}} placeholder found in region template")


def _replace_ellada2_logo_in_doc(doc: Document) -> None:
    """Replace {ELLADA2_LOGO} placeholder with the Ellada 2.0 / NextGenerationEU logo."""
    if not ELLADA2_LOGO_PATH.exists():
        print(f"  ! Ellada 2.0 logo file not found: {ELLADA2_LOGO_PATH}")
        return

    replaced = 0
    for para in _iter_paragraphs(doc):
        full_text = "".join(r.text for r in para.runs)
        if "{ELLADA2_LOGO}" not in full_text:
            continue
        for r in para.runs:
            r.text = ""
        try:
            run = para.add_run()
            docx_pictures.add_picture(run, ELLADA2_LOGO_PATH, width=Cm(8.9))
            replaced += 1
            print(f"  [OK] Replaced {{ELLADA2_LOGO}} placeholder {replaced} with Ellada 2.0 logo")
        except Exception as exc:
            print(f"  ! Failed to insert Ellada 2.0 logo image: {exc}")

    if replaced == 0:
        print(f"  ! No {{ELLADA2_LOGO}} placeholder found in region template")


B_SECTION_HEADING = "Β. Αναλυτική παρουσίαση αποτελεσμάτων ανά γέφυρα"


def _add_b_heading(doc: Document):
    """Insert the single 'B' section heading into the document; returns it."""
    # Region template uses Heading 2 for A, so use Heading 2 for B as well
    try:
        para = doc.add_paragraph(B_SECTION_HEADING, style="Heading 2")
        # Ensure the run is bold
        for run in para.runs:
            run.bold = True
    except KeyError:
        para = doc.add_paragraph()
        run = para.add_run(B_SECTION_HEADING)
        run.bold = True
        run.font.size = Pt(14)
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return para


_BRIDGE_HEADING = re.compile(r"^(\s*)\d+(?=\.(?!\d))")    # «7.<tab>…», not «7.1 …»
_LEADING_CHAPTER = re.compile(r"^(\s*)\d+(?=\.\d)")


def _renumber_leading(para, pattern: re.Pattern, seq: int) -> None:
    """Put `seq` in place of the number `pattern` finds at the start of
    `para`, keeping the runs and their formatting (colour, font, bold).
    When the number is split over runs, the text moves into the first run."""
    text = "".join(r.text for r in para.runs)
    first = next((r for r in para.runs if r.text.strip()), None)
    if first is None:
        return
    if pattern.match(first.text):
        first.text = pattern.sub(lambda m: f"{m.group(1)}{seq}", first.text, count=1)
        return
    new = pattern.sub(lambda m: f"{m.group(1)}{seq}", text, count=1)
    for r in para.runs:
        r.text = ""
    first.text = new


def _renumber_bridge_chapter(source: Document, seq: int, fallback_name: str) -> None:
    """Number one bridge's chapter as chapter `seq` of the region report (in place).

    Call it after _strip_through_b_heading: the first Heading 3 «N.<tab>Name»
    left is then the bridge's own heading. A chapter is written as chapter 1
    when it is generated on its own (the Smart Bridges GUI makes them one at a
    time) and as chapter N by generate_region_report; either way the heading
    becomes «seq.<tab>Name» and every numbered subheading («1.2 …», «1.4.3 …»)
    gets `seq` as its first number. Only the number changes: the runs keep
    their own formatting (the heading's explicit black, Arial). Before
    08/12/2026 the heading lookup ran before the strip and matched «1.
    Πλαίσιο ερμηνείας…», which the strip then removed: every bridge stayed
    «1.», and the app's chapters kept «1.x» subheadings as well.

    A heading with no name after its number gets `fallback_name` (the code).
    No Heading 3 with a number: the chapter is left as it is, with a warning,
    and no other paragraph is promoted to a heading."""
    heading_done = False
    for para in source.paragraphs:
        style = para.style.name if para.style is not None else ""
        if not style.startswith("Heading"):
            continue
        text = "".join(r.text for r in para.runs)
        if not heading_done:
            if style == "Heading 3" and _BRIDGE_HEADING.match(text):
                if text.split(".", 1)[1].strip():
                    _renumber_leading(para, _BRIDGE_HEADING, seq)
                else:                                   # «3.» with no name
                    for r in para.runs[1:]:
                        r.text = ""
                    para.runs[0].text = f"{seq}.\t{fallback_name}"
                heading_done = True
            continue
        if _LEADING_CHAPTER.match(text):
            _renumber_leading(para, _LEADING_CHAPTER, seq)
    if not heading_done:
        print(f"  ! {fallback_name}: no numbered bridge heading (Heading 3) found; "
              f"the chapter keeps its own numbers")


def _strip_b_heading_only(source: Document) -> None:
    """Remove only the B section heading from source (in-place), keeping bridge subheading."""
    body = source.element.body
    for para in source.paragraphs:
        text = "".join(r.text for r in para.runs).strip()
        if B_SECTION_HEADING in text or text.replace("\t", " ") == B_SECTION_HEADING:
            body.remove(para._element)
            return


def _strip_through_b_heading(source: Document) -> bool:
    """Remove the B section heading and everything ahead of it (in-place).

    A per-bridge document opens with the two static chapters main.py puts in
    front of its B heading («Πλαίσιο ερμηνείας», «Συντελεστές»). The region
    document carries them once, ahead of its introduction, so here they go
    with the heading -- left in, they followed the region's own B heading and
    were repeated for every bridge. Returns False, removing nothing, when the
    heading is not found."""
    body = source.element.body
    for para in source.paragraphs:
        text = "".join(r.text for r in para.runs).strip()
        if B_SECTION_HEADING in text or text.replace("\t", " ") == B_SECTION_HEADING:
            for el in list(body.iterchildren()):
                body.remove(el)
                if el is para._element:
                    return True
    return False


def _strip_b_heading_from_doc(source: Document) -> None:
    """Remove the B section heading and the bridge name subheading from source (in-place)."""
    body = source.element.body
    to_remove = []
    for para in source.paragraphs:
        text = "".join(r.text for r in para.runs).strip()
        # Remove B section heading (handles tab or space after Β.)
        if B_SECTION_HEADING in text or text.replace("\t", " ") == B_SECTION_HEADING:
            to_remove.append(para._element)
            continue
        # Remove the hardcoded "1.\tBridge Name" subheading from bridge template
        if re.match(r"^1\.\s+", text):
            to_remove.append(para._element)
    for el in to_remove:
        body.remove(el)


# ---------------------------------------------------------------------------
# Per-bridge report generation (delegates to main.generate_bridge_docx)
# ---------------------------------------------------------------------------
def region_code_of(code_name: str) -> str:
    """'ΗΠΕ' from 'ΗΠΕ_011_ΚΟΡ'."""
    return code_name.split("_")[0]


def _generate_bridge_docx(
    code_name: str,
    idx: int,
    bridge_template: Path,
    out_dir: Path,
    global_tags: dict,
    force: bool = False,
    session = None,
    csrftoken: str = "",
    region_code: str = "",
    source_influence_lines: list[InfluenceLine] | None = None,
) -> Optional[Path]:
    """Render and enrich a single bridge .docx via main.generate_bridge_docx.

    If the output file already exists and force=False, skip re-generation.
    Returns path or None on failure.
    """
    bridge_dir = out_dir
    bridge_path = bridge_dir / f"{code_name}.docx"
    if bridge_path.exists() and not force:
        print(f"    [skip] {code_name}.docx already exists (use --force to regenerate)")
        return bridge_path

    extra_tags = dict(global_tags)
    extra_tags["CODE_NAME"] = code_name
    extra_tags["BRIDGE_NUMBER"] = str(idx)

    return generate_bridge_docx(
        code_name=code_name,
        template=bridge_template,
        out_dir=bridge_dir,
        extra_tags=extra_tags,
        bridge_number=idx,
        session=session,
        csrftoken=csrftoken,
        region_code=region_code,
        source_influence_lines=source_influence_lines,
    )


# ---------------------------------------------------------------------------
# Main region report assembly
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Cover: the same title block as the TER and Bimonthly reports
# ---------------------------------------------------------------------------
COVER_KICKER = "ΤΕΧΝΙΚΗ ΕΚΘΕΣΗ ΠΙΛΟΤΙΚΗΣ ΛΕΙΤΟΥΡΓΙΑΣ"
COVER_BRIDGE_PREFIX = "Κώδ. Γέφυρας:"
COVER_METADATA_PREFIXES = (COVER_BRIDGE_PREFIX, "Περίοδος Αναφοράς:")


def _rebuild_cover_title_block(doc: Document, bridge_code: str = "") -> bool:
    """Turn the region template's two floating text boxes («ΠΕΡΙΦΕΡΕΙΑ
    {REGION}», «ΤΕΧΝΙΚΗ ΕΚΘΕΣΗ ΑΠΟΤΕΛΕΣΜΑΤΑ ΠΙΛΟΤΙΚΗΣ ΛΕΙΤΟΥΡΓΙΑΣ») into the
    right-aligned body title block the TER and Bimonthly covers use: kicker,
    region, period -- placed after the logo table, before the official table.

    Runs BEFORE placeholder substitution (the new paragraphs carry {REGION}
    and {DATE_RANGE}); cover_page.restyle_title_block() gives them their
    hierarchy afterwards. Any other shape anchored to the same paragraph (the
    template's tall decorative band) is left in place. Returns False, doing
    nothing, if the template does not look like that.
    """
    body = doc.element.body
    anchor = None
    for el in body.iterchildren():
        if el.tag == qn("w:p") and el.findall(".//" + qn("w:txbxContent")):
            text = "".join(t.text or "" for t in el.iter(qn("w:t")))
            if "ΠΕΡΙΦΕΡΕΙΑ" in text:
                anchor = el
                break
    if anchor is None:
        return False

    # Drop the runs that carry a text box (mc:AlternateContent / w:pict whose
    # content has text); shapes without text stay.
    for run in list(anchor.iter(qn("w:r"))):
        boxes = run.findall(".//" + qn("w:txbxContent"))
        if boxes and any("".join(t.text or "" for t in b.iter(qn("w:t"))).strip() for b in boxes):
            run.getparent().remove(run)

    # The logo table is the first table; the block goes right after it.
    logo_tbl = next((el for el in body.iterchildren() if el.tag == qn("w:tbl")), None)
    if logo_tbl is None:
        return False

    from docx.oxml import OxmlElement
    lines = [COVER_KICKER, "ΠΕΡΙΦΕΡΕΙΑ {REGION}", "Περίοδος Αναφοράς: {DATE_RANGE}"]
    if bridge_code:
        # A document for one bridge names it, as the TER and Bimonthly covers do.
        lines.insert(2, f"{COVER_BRIDGE_PREFIX} {bridge_code}")
    previous = logo_tbl
    for line in lines:
        p = OxmlElement("w:p")
        pPr = OxmlElement("w:pPr")
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "right")
        pPr.append(jc)
        p.append(pPr)
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = line
        r.append(t)
        p.append(r)
        previous.addnext(p)
        previous = p

    # The official table's «ΠΕΡΙΟΔΟΣ ΑΝΑΦΟΡΑΣ:» cell is empty in this template
    # (the TER and Bimonthly covers carry {DATE_RANGE} there); fill it so the
    # same substitution pass completes it.
    for tbl in body.iterchildren():
        if tbl.tag != qn("w:tbl"):
            continue
        for tr in tbl.findall(qn("w:tr")):
            cells = tr.findall(qn("w:tc"))
            if len(cells) >= 2 and "".join(t.text or "" for t in cells[0].iter(qn("w:t"))).strip() == "ΠΕΡΙΟΔΟΣ ΑΝΑΦΟΡΑΣ:" \
                    and not "".join(t.text or "" for t in cells[1].iter(qn("w:t"))).strip():
                cell_p = cells[1].find(qn("w:p"))
                if cell_p is not None:
                    r = OxmlElement("w:r")
                    t = OxmlElement("w:t")
                    t.text = "{DATE_RANGE}"
                    r.append(t)
                    cell_p.append(r)
    return True


def _restyle_cover(doc: Document) -> None:
    """Apply the shared cover hierarchy to the block built above. Runs last,
    after every font pass. Only the paragraphs up to the official table are
    considered, so a later «Περίοδος Αναφοράς» cannot be mistaken for it."""
    body = doc.element.body
    block = []
    tables_seen = 0
    for el in body.iterchildren():
        if el.tag == qn("w:tbl"):
            tables_seen += 1
            if tables_seen == 2:
                break
            continue
        if el.tag == qn("w:p") and tables_seen == 1:
            block.append(el)
    paragraphs = [cover_page.Paragraph(el, None) for el in block]
    cover_page.normalise_run_fonts(doc)
    if not cover_page.restyle_title_block(paragraphs, kicker_prefix="ΤΕΧΝΙΚΗ ΕΚΘΕΣΗ",
                                          kicker_text=COVER_KICKER,
                                          metadata_prefixes=COVER_METADATA_PREFIXES):
        print("  ! cover title block not found; leaving the template's layout alone")


def _enforce_report_formatting(doc: Document) -> None:
    for para in _iter_paragraphs(doc):
        text = "".join(run.text for run in para.runs).strip()
        if para.style and para.style.name == "Heading 4":
            for run in para.runs:
                run.bold = True
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)
        if para.style and para.style.name == "Heading 5":
            para.paragraph_format.space_before = Pt(12)
            for run in para.runs:
                run.bold = True
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)
        if text.startswith("Στη ") and " MB κυψελοειδών δεδομένων" in text:
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if text.startswith("Παρακάτω παρουσιάζονται συνοπτικά οι μετρήσεις παραμορφώσεων"):
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if text.startswith("Παρακάτω παρουσιάζονται οι καθημερινές μετρήσεις θερμοκρασίας"):
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if text.startswith("Στα παρακάτω διαγράμματα παρουσιάζονται οι χρονοσειρές των μετρήσεων παραμόρφωσης"):
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if text.startswith("Κατά την διάρκεια της περιόδου παρακολούθησης αναγνωρίζονται τα «Γεγονότα»"):
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if para.style and para.style.name == "Caption":
            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            for run in para.runs:
                run.font.size = Pt(10)
                run.font.name = "Arial"


def generate_region_report(
    region_api_name: Optional[str],
    bridges_txt: Optional[Path],
    bridge_template: Path,
    region_template: Path,
    out_path: Path,
    skip_bridge_gen: bool = False,
    force: bool = False,
    influence_lines_dir: Path | None = None,
) -> bool:
    """True when the region report was assembled -- also when some bridges
    had no chapter and were left out (named in the log and in
    <report>_issues.xlsx) -- and False when there was nothing to assemble;
    main() turns False into exit code 2, which the batch scripts report as
    a failure.

    1. Get list of code_names (API or txt).
    2. Fetch region metadata.
    3. Collect pilot date range.
    4. Render per-bridge .docx files.
    5. Open region_template, replace {REGION}, {DATE_RANGE}, {CONTENTS}, logos.
    6. Append each bridge .docx as a section.
    7. Save combined report.
    """
    # --- Step 1: code names ---
    code_names: list[str] = []
    region_meta: dict = {}

    if region_api_name:
        print(f"Fetching bridges for region '{region_api_name}' from API...")
        code_names, region_meta = fetch_region_bridges(region_api_name)
        print(f"Found {len(code_names)} bridges: {code_names}")
    elif bridges_txt:
        code_names = read_bridges_txt(bridges_txt)
        print(f"Read {len(code_names)} bridges from {bridges_txt}: {code_names}")
        # Extract region code from first bridge (e.g., "ΚΡ_001_ΠΕΡ" -> "ΚΡ")
        if code_names:
            region_code = code_names[0].split("_")[0]
            print(f"Extracted region code: {region_code}, fetching region meta from API...")
            try:
                _, region_meta = fetch_region_bridges(region_code)
                print(f"  Region meta: {region_meta}")
            except Exception as exc:
                print(f"  ! Could not fetch region meta for '{region_code}': {exc}")
                region_meta = {"region_code": region_code, "region_name_el_report": region_code}
    else:
        print("ERROR: Provide --region or --bridges")
        sys.exit(1)

    if not code_names:
        print("No bridges found. Aborting.")
        return False

    source_lines = {}
    if influence_lines_dir is not None:
        if skip_bridge_gen:
            raise ValueError("--influence-lines-dir requires bridge generation")
        source_lines = select_influence_lines(load_influence_lines(influence_lines_dir), code_names)
        if not any(source_lines.values()):
            raise ValueError(f"No influence lines match the selected bridges in {influence_lines_dir}")
    elif not skip_bridge_gen:
        pending = [code for code in code_names if force or not (out_path.parent / f"{code}.docx").exists()]
        source_lines = stage_onedrive_influence_lines(
            pending, out_path.parent, region_code=region_meta.get("region_code", "") if region_api_name else "",
        )

    # --- Step 2: date range ---
    print("Collecting pilot date range...")
    min_start, max_finish = _collect_date_range(code_names)
    # Convert dates from YYYY-MM-DD to DD/MM/YYYY format
    from datetime import datetime
    if min_start:
        try:
            min_start = datetime.strptime(min_start[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
        except (ValueError, IndexError):
            pass
    if max_finish:
        try:
            max_finish = datetime.strptime(max_finish[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
        except (ValueError, IndexError):
            pass
    date_range = f"{min_start} - {max_finish}" if min_start or max_finish else ""
    print(f"Date range: {date_range}")

    region_display = region_meta.get("region_name_el_report", region_meta.get("region_name_el", ""))
    print(f"Region: {region_display}")

    # --- Step 3: logo ---
    logo_path = _get_logo_path(region_display)
    # If logo not found, try nominative form (region_name_el) instead of genitive (region_name_el_report)
    if not logo_path:
        logo_path = _get_logo_path(region_meta.get("region_name_el", ""))
    print(f"Logo: {logo_path}")

    # --- Step 4: per-bridge .docx files ---
    out_dir = out_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    # A bridge whose chapter is missing used to be left out of the region
    # report without a word (`if bp: append`), and the report was saved. Now
    # its chapter is generated again after the others when the server was the
    # cause (report_batch.run_with_deferral, as main.py does), and a region
    # report with a bridge still missing is NOT assembled: the bridges are
    # listed in <report>_issues.xlsx and the log. Running the same command
    # again reuses the chapters already made and generates only the missing
    # ones (08/12/2026).
    import issue_log
    issue_log.clear_issues()
    made: dict[str, Path] = {}
    if skip_bridge_gen:
        print("  --skip-bridge-gen: using existing per-bridge .docx files from output dir")
        for code_name in code_names:
            p = out_dir / f"{code_name}.docx"
            if p.exists():
                made[code_name] = p
                print(f"    Found {p.name}")
            else:
                print(f"    ! Missing {p.name}")
                issue_log.add_issue("chapter missing", bridge=code_name,
                                    reason=f"{p.name} not found (--skip-bridge-gen)")
    else:
        # Shared Resensys session for all bridges in this region
        session, csrftoken = None, ""
        if measurement_source() == "api":
            try:
                from bridge_info import resensys_login
                session, csrftoken = resensys_login()
            except Exception as exc:
                print(f"  ! Resensys login failed (WLS charts will be skipped): {exc}")

        from report_batch import run_with_deferral, gave_up_count

        def _one_bridge(job):
            idx, code_name = job
            print(f"\n  [{idx}/{len(code_names)}] Processing {code_name}...")
            before = gave_up_count()
            bp = _generate_bridge_docx(
                code_name=code_name,
                idx=idx,
                bridge_template=bridge_template,
                out_dir=out_dir,
                global_tags={},
                force=force or influence_lines_dir is not None,
                session=session,
                csrftoken=csrftoken,
                region_code=region_code_of(code_name),
                source_influence_lines=source_lines.get(code_name),
            )
            if bp:
                made[code_name] = Path(bp)
            elif gave_up_count() == before:
                # Not the server (that case returns normally and is set aside
                # by run_with_deferral): a stage failed or the data were
                # incomplete. Not retried.
                raise RuntimeError("no document: data missing or a stage failed (see the log above)")

        _done, still_unavailable, errors = run_with_deferral(
            list(enumerate(code_names, start=1)), _one_bridge,
            describe=lambda job: job[1], log=lambda m: print(f"  {m}"))
        for _idx, code_name in still_unavailable:
            if code_name not in made:
                issue_log.add_issue("not issued", bridge=code_name,
                                    reason="server unavailable on the last retry (data missing)")
        for (_idx, code_name), exc in errors:
            issue_log.add_issue("not issued", bridge=code_name, reason=str(exc))

    bridge_paths = [made[c] for c in code_names if c in made]
    missing = [c for c in code_names if c not in made]
    print(f"\n  Per-bridge files: {bridge_paths}")
    issues_file = out_path.with_name(f"{out_path.stem}_issues.xlsx")
    if missing:
        # Assembled all the same, with the bridges that have a chapter (the
        # user's rule, 08/12/2026): a missing bridge must not hold back the
        # region. It is named here and in the issues list beside the report.
        print(f"\n  [INCOMPLETE] {out_path.name}: {len(missing)} of {len(code_names)} bridge(s) "
              f"have no chapter and are left out: {', '.join(missing)}.")
        try:
            issues_path = issue_log.save_issues(issues_file)
        except OSError as exc:  # e.g. the previous list still open in Excel
            issues_path = None
            print(f"  ! The list of issues could not be saved to {issues_file.name}: {exc}")
        if issues_path:
            print(f"  The list is in {issues_path}.")
        print("  To add them, run the same command again later: the chapters already made are "
              "reused (unless --force) and only the missing ones are generated.")
    elif issues_file.exists():
        try:
            issues_file.unlink()  # an earlier run's list; nothing is missing now
        except OSError:
            pass

    if not bridge_paths:
        print(f"\n  [NOT ASSEMBLED] {out_path.name}: no bridge has a chapter.")
        # A previous run's report at the expected path would read as this
        # run's result: move it aside (kept, not deleted).
        if out_path.exists():
            stale = out_path.with_name(f"{out_path.stem}_ΠΡΟΗΓΟΥΜΕΝΗ{out_path.suffix}")
            try:
                os.replace(out_path, stale)
                print(f"  The previous {out_path.name} was renamed {stale.name}.")
            except OSError as exc:
                print(f"  ! The previous {out_path.name} is still in place ({exc}); it is NOT this run's.")
        return False

    assemble_region_report(bridge_paths, out_path, region_template=region_template,
                           region_display=region_display, date_range=date_range,
                           logo_path=logo_path)
    print(f"\nRegion report saved: {out_path}"
          + (f" (without {', '.join(missing)})" if missing else ""))
    # The shared folder on the Windows machine these are issued from. Elsewhere
    # "C:/..." is a relative path, and the copy made a "C:" folder in the project.
    if REGIONAL_REPORTS_DIR.is_absolute():
        try:
            REGIONAL_REPORTS_DIR.mkdir(parents=True, exist_ok=True)
            shutil.copy2(str(out_path), str(REGIONAL_REPORTS_DIR / out_path.name))
            print(f"  Copied to: {REGIONAL_REPORTS_DIR / out_path.name}")
        except Exception as e:
            print(f"  ! Failed to copy to regional reports dir: {e}")
    return True


def assemble_region_report(
    bridge_paths: list[Path],
    out_path: Path,
    *,
    region_template: Path,
    region_display: str,
    date_range: str,
    logo_path: Optional[Path] = None,
    bridge_codes: Optional[list[str]] = None,
) -> Path:
    """The region template's front matter (cover, official table, «Α. Εισαγωγή»)
    followed by the given per-bridge documents, saved as out_path.

    `bridge_codes`, the code names of bridge_paths in order, is for a caller
    whose files are not named <code_name>.docx (add_front_matter). With it, a
    document of ONE bridge names that bridge on the cover, under the region.
    """
    bridge_code = bridge_codes[0] if bridge_codes and len(bridge_paths) == 1 else ""
    # --- Step 5: open region template, replace placeholders ---
    print(f"\nOpening region template: {region_template}")
    region_doc = Document(str(region_template))
    # The template's Greek was stored double-encoded (UTF-8 read as cp1253);
    # repair it before anything matches on text. Then the cover's floating
    # text boxes become the TER/Bimonthly title block.
    cover_page.repair_double_encoded_greek(region_doc)
    _rebuild_cover_title_block(region_doc, bridge_code)
    _set_doc_font(region_doc)

    # Replace text placeholders
    from datetime import datetime as _dt
    region_tags = {
        "REGION": region_display,
        "DATE_RANGE": date_range,
        "DATE": _dt.now().strftime("%d/%m/%Y"),
    }
    for para in _iter_paragraphs(region_doc):
        _replace_in_paragraph(para, region_tags)

    # Insert TOC at {CONTENTS}
    _insert_toc(region_doc)

    # Replace logo images
    if logo_path:
        _replace_logos_in_doc(region_doc, logo_path)

    # Replace Ellada 2.0 / NextGenerationEU logo
    _replace_ellada2_logo_in_doc(region_doc)

    _restyle_cover(region_doc)

    # Πλαίσιο ερμηνείας + Συντελεστές, once, ahead of «Α. Εισαγωγή» -- the
    # chapters every per-bridge document opens with (main.generate_bridge_docx)
    # and that are taken out of each one below. Anchored on the first heading,
    # as there, so a retitled template still places them.
    intro_heading = next(
        (p for p in region_doc.paragraphs
         if p.style is not None and (p.style.name or "").startswith("Heading")
         and p.text.strip()), None)
    if intro_heading is not None:
        report_preamble.insert_before(
            region_doc, intro_heading, start_number=1, heading_level=2, body_size=10)
    else:
        print("  ! no heading found; Πλαίσιο ερμηνείας/Συντελεστές not inserted")

    # --- Step 6: append bridge sections using docxcompose Composer ---
    # Add the 'B' heading once before the first bridge
    if bridge_paths:
        _add_b_heading(region_doc)
        # Copy heading styles from the first bridge doc so appended Heading 4/5
        # paragraphs are recognized in the merged document
        _copy_styles_from_source(region_doc, Document(str(bridge_paths[0])))

    composer = Composer(region_doc)

    for seq, bridge_path in enumerate(bridge_paths, start=1):
        print(f"  Appending {bridge_path.name}...")
        bridge_doc = Document(str(bridge_path))
        code_name = bridge_codes[seq - 1] if bridge_codes else bridge_path.stem
        # Remove the B heading from the bridge doc, with the opening chapters
        # ahead of it; the region doc already has its own of both
        if not _strip_through_b_heading(bridge_doc):
            print(f"  ! {bridge_path.name}: «{B_SECTION_HEADING}» not found; "
                  f"its opening chapters are appended with it")
        # Then number the bridge's heading and subheadings as chapter `seq`
        _renumber_bridge_chapter(bridge_doc, seq, code_name)
        # Remove the per-bridge trailing Ellada 2.0 logo; the region report adds its own at the end
        _strip_trailing_logo(bridge_doc)

        # Start each bridge on a new page (except the first, which is right after B heading)
        if seq > 1:
            add_page_break(composer.doc)
        composer.append(bridge_doc)

    # Save the merged document
    _enforce_report_formatting(composer.doc)
    add_ellada2_logo(composer.doc)
    version = report_stamp.stamp(composer.doc, 'Pilot')
    out_path.parent.mkdir(parents=True, exist_ok=True)
    composer.save(str(out_path))
    print(f"Version: {version}")
    return out_path


def _format_window(start: str, end: str) -> str:
    """('2025-09-18', '2025-11-18') -> '18/09/2025 - 18/11/2025', as on the cover."""
    from datetime import datetime
    shown = []
    for value in (start, end):
        try:
            shown.append(datetime.strptime(str(value)[:10], "%Y-%m-%d").strftime("%d/%m/%Y"))
        except (ValueError, IndexError):
            shown.append(str(value or ""))
    return " - ".join(shown) if any(shown) else ""


def add_front_matter(
    bridge_paths: list[Path],
    out_path: Path,
    *,
    code_names: list[str],
    date_range: tuple[str, str] = ("", ""),
    region_template: Optional[Path] = None,
) -> Path:
    """Bridge reports that are already on disk, as one document with the region
    report's front matter.

    generate_bridge_docx writes a bridge's section on its own -- it opens at
    «Β. Αναλυτική παρουσίαση αποτελεσμάτων ανά γέφυρα», being one chapter of
    the region document. This puts the same cover, official table and
    introduction in front of the given bridges, for a caller that generates
    them itself and one at a time (the Smart Bridges GUI): one bridge, whose
    cover then names it, or several of one region. `code_names` are theirs in
    order; the region is read off the first ("ΚΡ_004_ΓΙΟ" -> "ΚΡ"), as
    generate_region_report does for a list. `date_range` is the period on the
    cover, as ('YYYY-MM-DD', 'YYYY-MM-DD').
    """
    region_code = code_names[0].split("_")[0]
    try:
        _codes, region_meta = fetch_region_bridges(region_code)
    except Exception as exc:
        print(f"  ! Could not fetch region meta for '{region_code}': {exc}")
        region_meta = {}
    region_display = (region_meta.get("region_name_el_report")
                      or region_meta.get("region_name_el") or region_code)
    logo_path = (_get_logo_path(region_display)
                 or _get_logo_path(region_meta.get("region_name_el", "")))
    return assemble_region_report(
        [Path(p) for p in bridge_paths], Path(out_path),
        region_template=region_template or Path(__file__).parent / "region_template.docx",
        region_display=region_display,
        date_range=_format_window(*date_range),
        logo_path=logo_path,
        bridge_codes=list(code_names),
    )


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def main() -> None:
    ap = argparse.ArgumentParser(description="Generate region report combining all bridge reports.")
    source = ap.add_mutually_exclusive_group(required=True)
    source.add_argument(
        "--region",
        default=None,
        help="Region code passed to API (e.g. ΚΡ, ΔΕ). All bridges in that region are included.",
    )
    source.add_argument(
        "--bridges",
        type=Path,
        default=None,
        help="Path to bridges.txt (one code_name per line). Region meta fetched from first bridge.",
    )
    ap.add_argument(
        "--template",
        required=True,
        type=Path,
        help="Path to per-bridge .docx template.",
    )
    ap.add_argument(
        "--region-template",
        type=Path,
        default=Path(__file__).parent / "region_template.docx",
        help="Path to region .docx template. Default: region_template.docx next to this script.",
    )
    ap.add_argument(
        "--out",
        type=Path,
        default=None,
        help="Output .docx path. Default: output/region_<code>.docx",
    )
    ap.add_argument(
        "--skip-bridge-gen",
        action="store_true",
        help="Skip per-bridge .docx generation and use existing files from the output dir.",
    )
    ap.add_argument(
        "--force",
        action="store_true",
        help="Regenerate all per-bridge .docx files even if they already exist in the output dir.",
    )
    ap.add_argument("--influence-lines-dir", type=Path,
                    help="Local PNG/TXT pairs for the selected bridges")
    add_source_argument(ap)
    args = ap.parse_args()
    os.environ["PILOT_MEASUREMENT_SOURCE"] = args.measurement_source

    out_path = args.out
    if out_path is None:
        if args.region:
            region_slug = safe_filename(args.region)
        else:
            region_slug = safe_filename(args.bridges.stem) if args.bridges else "bridges"
        out_path = Path("output") / f"region_{region_slug}.docx"

    assembled = generate_region_report(
        region_api_name=args.region,
        bridges_txt=args.bridges,
        bridge_template=args.template,
        region_template=args.region_template,
        out_path=out_path,
        skip_bridge_gen=args.skip_bridge_gen,
        force=args.force,
        influence_lines_dir=args.influence_lines_dir,
    )
    if not assembled:
        sys.exit(2)  # the batch scripts check the exit code, not the output


if __name__ == "__main__":
    main()
