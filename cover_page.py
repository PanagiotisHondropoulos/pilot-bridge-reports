"""Cover-page typography shared by the report projects.

This file is IDENTICAL in bimonthly-bridge-reports-main and
pilot-bridge-reports-mf (the Bimonthly test suite checks). It is the TER
report's cover treatment (TER/ter_docx.py, _restyle_cover_title_block and
friends), lifted out and parameterised so the three deliverables open the
same way.

The design, as the TER review settled it after two rounds ("improve
aesthetically", "improve the layout design"): the problem was never the
wording but the lack of hierarchy -- label, bridge name and every metadata
line at 20-24 pt, nothing subordinate to anything. The block keeps the
template's alignment and position; what changes is rank:

    kicker    small, bold, letter-spaced, accent blue   ("ΔΙΜΗΝΙΑΙΑ ΑΝΑΦΟΡΑ")
    name      the single dominant element, 28 pt, closed by a hairline rule
    metadata  12 pt: grey label, dark bold value, even rhythm

restyle_title_block(paragraphs, ...) works on any list of python-docx
Paragraph objects -- body paragraphs, or paragraphs pulled out of a text box
or table cell with paragraphs_in(element) -- and matches on the literal
labels the template carries, so it must run AFTER placeholder substitution
and after any global font pass that would flatten its sizes.

Also here, because the pilot templates needed it: repair_double_encoded_greek
(doc) undoes Greek text stored as UTF-8 bytes read back as cp1253
("Ξ." for "Β."), run by run, merging adjacent runs where a run boundary
split a multibyte character.
"""
from __future__ import annotations

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph

FONT = "Arial"
COVER_ACCENT = RGBColor(0x1F, 0x4E, 0x79)   # deep blue, as used in the tables
COVER_INK = RGBColor(0x1A, 0x1A, 0x1A)      # near-black for the name
COVER_LABEL = RGBColor(0x6B, 0x6B, 0x6B)    # grey for metadata labels
COVER_KICKER_PT = 16
COVER_KICKER_AFTER_PT = 24
COVER_NAME_PT = 28
COVER_META_PT = 12
DEFAULT_METADATA_PREFIXES = ("Κώδ. Γέφυρας:", "Τοποθεσία:", "Περίοδος Αναφοράς:")

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


# ---------------------------------------------------------------------------
# Low-level run/paragraph helpers (verbatim from TER)
# ---------------------------------------------------------------------------
def set_char_spacing(run, twentieths_of_point: int) -> None:
    """Letter-spacing (w:spacing), which python-docx does not expose."""
    rPr = run._element.get_or_add_rPr()
    spacing = rPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        rPr.append(spacing)
    spacing.set(qn("w:val"), str(twentieths_of_point))


def set_bottom_rule(paragraph, colour: str = "1F4E79", size: int = 8) -> None:
    """A hairline under a paragraph, used to close the title block."""
    pPr = paragraph._element.get_or_add_pPr()
    borders = pPr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        pPr.append(borders)
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "6")
    bottom.set(qn("w:color"), colour)
    borders.append(bottom)


def _force_font(run, font: str = FONT) -> None:
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font)
    for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rFonts.get(qn(theme_attr)) is not None:
            del rFonts.attrib[qn(theme_attr)]


def rewrite_runs(paragraph, pieces: list[tuple[str, dict]]) -> None:
    """Replace a paragraph's runs with (text, style) pairs, keeping the paragraph."""
    for run in list(paragraph.runs):
        run._element.getparent().remove(run._element)
    for text, style in pieces:
        run = paragraph.add_run(text)
        run.font.name = FONT
        run.font.size = Pt(style.get("size", COVER_META_PT))
        run.font.bold = style.get("bold", False)
        run.font.color.rgb = style.get("colour", COVER_INK)
        if style.get("spacing"):
            set_char_spacing(run, style["spacing"])
        _force_font(run)


def normalise_run_fonts(doc, font: str = FONT) -> None:
    """Force every run to the report font, including runs in tables and
    text boxes. Style-level fixes miss direct run formatting; theme
    attributes are stripped as well, since they override an explicit name."""
    body = doc.element.body
    for rPr in body.iter(qn("w:rPr")):
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            continue
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), font)
        for theme_attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            if rFonts.get(qn(theme_attr)) is not None:
                del rFonts.attrib[qn(theme_attr)]


def paragraphs_in(element, parent=None) -> list[Paragraph]:
    """python-docx Paragraph objects for every w:p under `element` (a text
    box's w:txbxContent, a table cell, the body...), in document order."""
    return [Paragraph(p, parent) for p in element.iter(qn("w:p"))]


# ---------------------------------------------------------------------------
# The title block
# ---------------------------------------------------------------------------
def restyle_title_block(paragraphs: list[Paragraph], kicker_prefix: str, kicker_text: str,
                        metadata_prefixes: tuple[str, ...] = DEFAULT_METADATA_PREFIXES,
                        name_index: int | None = None) -> bool:
    """Give a cover title block its hierarchy. Returns False if the kicker
    paragraph was not found (the caller then leaves the template alone).

    `paragraphs` is the block in order; the kicker is the first paragraph
    starting with `kicker_prefix`, the name the next non-empty one (or
    `name_index` into `paragraphs` if given), and the metadata every
    following paragraph that starts with one of `metadata_prefixes`, until
    the first that does not.
    """
    kicker_idx = next((i for i, p in enumerate(paragraphs)
                       if p.text.strip().startswith(kicker_prefix)), None)
    if kicker_idx is None:
        return False

    kicker = paragraphs[kicker_idx]
    rewrite_runs(kicker, [(kicker_text, {
        "size": COVER_KICKER_PT, "bold": True, "colour": COVER_ACCENT, "spacing": 60,
    })])
    kicker.paragraph_format.space_after = Pt(COVER_KICKER_AFTER_PT)

    if name_index is None:
        name_index = next((i for i in range(kicker_idx + 1, len(paragraphs))
                           if paragraphs[i].text.strip()), None)
    if name_index is not None:
        name = paragraphs[name_index]
        rewrite_runs(name, [(name.text.strip(), {
            "size": COVER_NAME_PT, "bold": True, "colour": COVER_INK,
        })])
        fmt = name.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(10)
        set_bottom_rule(name)

    start = (name_index if name_index is not None else kicker_idx) + 1
    for paragraph in paragraphs[start:]:
        text = paragraph.text.strip()
        if not text:
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            continue
        prefix = next((p for p in metadata_prefixes if text.startswith(p)), None)
        if prefix is None:
            break
        value = text[len(prefix):].strip()
        rewrite_runs(paragraph, [
            (prefix + " ", {"size": COVER_META_PT, "colour": COVER_LABEL}),
            (value, {"size": COVER_META_PT, "bold": True, "colour": COVER_INK}),
        ])
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(4)
    return True


# ---------------------------------------------------------------------------
# Double-encoded Greek
# ---------------------------------------------------------------------------
def _to_original_bytes(text: str) -> bytes | None:
    """Reverse the misreading: each character back to the byte it came from.

    The misreading was cp1253, but with the code page's undefined positions
    (0x81, 0x88, 0x8A, 0x8C, 0x8E, 0x8F, 0x90, 0x98, 0x9A, 0x9C, 0x9E, 0x9F,
    0xAA, 0xD2, 0xFF) passed through as the same-numbered Latin-1 control or
    Unicode point -- which is how "\x9d" ends up inside a Greek word. So:
    cp1253 where it is defined, the raw code point otherwise.
    """
    out = bytearray()
    for ch in text:
        try:
            out += ch.encode("cp1253")
        except UnicodeEncodeError:
            if ord(ch) < 256:
                out.append(ord(ch))
            else:
                return None
    return bytes(out)


def _undouble(text: str) -> str | None:
    """'Ξ.' -> 'Β.' if `text` is UTF-8 bytes misread as cp1253, else None."""
    if not text:
        return None
    raw = _to_original_bytes(text)
    if raw is None:
        return None
    try:
        fixed = raw.decode("utf-8")
    except UnicodeDecodeError:
        return None
    return fixed if fixed != text else None


def _looks_double_encoded(text: str) -> bool:
    """Cheap pre-filter: a UTF-8 Greek letter misread as cp1253 always shows
    its lead byte as capital Xi (0xCE) or Omicron (0xCF), or one of the code
    page's undefined positions passed through as a C1 control. Genuine Greek
    text containing Ξ/Ο also passes this filter; _undouble() is the real test,
    since real cp1253 Greek never decodes as UTF-8 (lowercase letters are
    never continuation bytes)."""
    return any(c in "ΞΟ" or 0x80 <= ord(c) <= 0x9F for c in text)


def repair_double_encoded_greek(doc) -> int:
    """Fix Greek stored as UTF-8 bytes read as cp1253, everywhere in the body
    (tables and text boxes included). Each w:t is repaired on its own; when a
    run boundary split a multibyte character, consecutive w:t elements are
    merged into the first until the text decodes. Tabs and breaks between
    them are untouched. Returns the number of w:t elements fixed.
    """
    fixed = 0
    w_p, w_r, w_t = qn("w:p"), qn("w:r"), qn("w:t")

    def owner_paragraph(node):
        while node is not None and node.tag != w_p:
            node = node.getparent()
        return node

    for p in doc.element.body.iter(w_p):
        # This paragraph's own text elements only: a paragraph that anchors a
        # text box "contains" the box's w:t as well, and repairing those from
        # the outside merged the box's mc:Choice and mc:Fallback renderings.
        texts = [t for r in p.iter(w_r) if owner_paragraph(r) is p
                 for t in r if t.tag == w_t]
        i = 0
        while i < len(texts):
            text = texts[i].text or ""
            if not _looks_double_encoded(text):
                i += 1
                continue
            j = i
            merged = text
            repaired = _undouble(merged)
            while repaired is None and j + 1 < len(texts) and j - i < 8:
                j += 1
                merged += texts[j].text or ""
                repaired = _undouble(merged)
            if repaired is None:
                i += 1
                continue
            texts[i].text = repaired
            texts[i].set(_XML_SPACE, "preserve")
            for k in range(i + 1, j + 1):
                texts[k].text = ""
            fixed += 1
            i = j + 1
    return fixed
