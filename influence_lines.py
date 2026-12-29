"""Read matched plot and text files exported from a regional OneDrive folder."""

from dataclasses import dataclass
import json
from pathlib import Path
import re
import subprocess
import sys
from tempfile import mkdtemp
from unicodedata import normalize

from PIL import Image

SOURCE_SYNC = Path(__file__).resolve().parent.parent / "bridges_excell" / "daily_sync.py"
BRIDGE_CODE = r"[^_]+_\d{3}_[^_]+"
HOMOGLYPHS = str.maketrans("ΑΒΕΖΗΙΚΜΝΟΡΤΥΧ", "ABEZHIKMNOPTYX")


@dataclass(frozen=True)
class InfluenceLine:
    plot: Path | None
    description: str
    caption: str


def stage_onedrive_influence_lines(
    bridge_codes: list[str], out_dir: Path, *, region_code: str = "",
) -> dict[str, list[InfluenceLine] | None]:
    """Stage and validate a fresh OneDrive snapshot for all regions in this run."""
    if not bridge_codes:
        return {}
    if not SOURCE_SYNC.is_file():
        # The OneDrive sync is on Globiled's own machine only. Elsewhere (the
        # Smart Bridges app, the other PCs) each bridge gets None, which
        # add_influence_lines_section_to_docx reads as "take the Bridges
        # API's influence lines", as before 24/12/2026, instead of every
        # report failing on a script that is not there.
        print(f"OneDrive sync not on this computer ({SOURCE_SYNC}): influence lines from the Bridges API.")
        return {code: None for code in bridge_codes}
    regions: dict[str, list[str]] = {}
    for code in bridge_codes:
        prefix = region_code or code.split("_", 1)[0]
        if prefix == "ΒΕΘ" or code.startswith("ΒΕΘ"):
            prefix = "ΔΜΑ"
        regions.setdefault(prefix, []).append(code)

    out_dir.mkdir(parents=True, exist_ok=True)
    staging = Path(mkdtemp(prefix="influence-source-", dir=out_dir))
    result = {}
    for region, codes in sorted(regions.items()):
        if not re.fullmatch(r"[Α-Ω]{2,3}", region):
            raise ValueError(f"Could not determine the OneDrive region for {codes[0]}")
        destination = staging / region
        process = subprocess.run(
            [sys.executable, str(SOURCE_SYNC), "--stage-pilot-region", region,
             "--influence-only", "--out", str(destination)],
            capture_output=True, text=True,
        )
        if process.returncode:
            details = process.stderr.strip().splitlines()
            raise RuntimeError(f"OneDrive influence lines for {region}: {details[-1] if details else 'download failed'}")

        manifest = json.loads((destination / "source_manifest.json").read_text(encoding="utf-8"))
        files = manifest["files"]
        if not files:
            result.update((code, []) for code in codes)
            print(f"OneDrive {region}: no influence-line files in the source.")
            continue
        directory = destination / Path(files[0]["file"]).parent
        lines = load_influence_lines(directory)
        selected = select_influence_lines(lines, codes)
        result.update(selected)
        charts = sum(line.plot is not None for entries in selected.values() for line in entries)
        notes = sum(map(len, selected.values())) - charts
        print(f"OneDrive {region}: {charts} influence plots and {notes} notes for the selected bridges.")
    print(f"OneDrive source manifests: {staging}")
    return result


def select_influence_lines(
    source: dict[str, list[InfluenceLine]], bridge_codes: list[str],
) -> dict[str, list[InfluenceLine]]:
    def key(code):
        key = "_".join(part.strip() for part in normalize("NFC", code).upper().translate(HOMOGLYPHS).split("_"))
        if key == "KMA_KMA_005_A05":
            return "KMA_005_A05"
        if key == "KMA_019_TOP":
            return "KMA_019_TOΠ"
        return key

    by_code = {}
    for code, lines in source.items():
        by_code.setdefault(key(code), []).extend(lines)
    return {code: by_code.get(key(code), []) for code in bridge_codes}


def load_influence_lines(directory: Path) -> dict[str, list[InfluenceLine]]:
    """Validate pairs and index them by the exact bridge code in their names."""
    files = {}
    for path in sorted(directory.iterdir()):
        if not path.is_file() or path.suffix.lower() not in {".png", ".txt"}:
            continue
        stem = normalize("NFC", path.stem)
        key = (stem, path.suffix.lower())
        if key in files:
            raise ValueError(f"Duplicate influence-line file: {path.name}")
        files[key] = path

    if not files:
        raise ValueError(f"No influence-line files in {directory}")

    result = {}
    for stem in sorted({stem for stem, _ in files}):
        plot_code = re.fullmatch(rf"IL_({BRIDGE_CODE})_.+", stem)
        note_code = re.fullmatch(rf"(?:IL_)?({BRIDGE_CODE})", stem)
        plot = files.get((stem, ".png"))
        description_file = files.get((stem, ".txt"))
        if note_code and plot is None and description_file is not None:
            text = description_file.read_text(encoding="utf-8-sig").strip()
            if text and not re.search(r"^\s*Σχήμα\b", text, flags=re.MULTILINE | re.IGNORECASE):
                result.setdefault(note_code.group(1), []).append(InfluenceLine(None, text, ""))
                continue
        if plot_code is None or plot is None or description_file is None:
            raise ValueError(f"Invalid or incomplete influence-line pair: {stem}")
        with Image.open(plot) as image:
            if image.format != "PNG":
                raise ValueError(f"Expected PNG influence-line plot: {plot.name}")
            image.verify()

        text = description_file.read_text(encoding="utf-8-sig").strip()
        caption = re.search(r"^\s*Σχήμα\b", text, flags=re.MULTILINE | re.IGNORECASE)
        if caption is None or not text[:caption.start()].strip():
            raise ValueError(f"Missing description or figure caption: {description_file.name}")
        line = InfluenceLine(plot, text[:caption.start()].strip(), text[caption.start():].strip())
        result.setdefault(plot_code.group(1), []).append(line)
    return result
