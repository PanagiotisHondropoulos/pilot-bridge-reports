"""Pictures into a Word report, including the ones python-docx refuses.

python-docx (1.2.0) tells a JPEG only by the word "JFIF" or "Exif" at byte 6
of the file. A JPEG saved by Adobe software (Photoshop, "Save for Web")
starts with an "Adobe" (APP14) segment instead: a valid picture that Word,
browsers and Pillow open, but python-docx rejects with an
UnrecognizedImageError that has no message. On 08/12/2026, 11 of the 16
Epirus bridge photos on the Bridges server were such files: Pilot showed
«[Η εικόνα δεν είναι διαθέσιμη]» in their place and TER aborted the whole
report. CMYK JPEGs and formats python-docx does not read (WebP, for one)
fail the same way.

``add_picture`` is a drop-in for ``run.add_picture``: same arguments, same
return value (the InlineShape). When python-docx refuses the file, the same
picture is re-encoded by Pillow (RGB JPEG; PNG when it has transparency or
already was a PNG) and inserted. Only if that fails too is the original
error raised, so a caller's existing ``try``/``except`` behaves as before.
A path that cannot be read raises OSError, as before.

Used by Monthly, Bimonthly, Pilot and TER for every picture that does not
come from our own charts: bridge photos, the server's influence-line plots,
sensor installation photos and the logos.
"""
from __future__ import annotations

import io
import os
from pathlib import Path
from typing import BinaryIO, Union

ImageSource = Union[str, os.PathLike, BinaryIO]


def _read(image: ImageSource) -> bytes:
    if isinstance(image, (str, os.PathLike)):
        return Path(image).read_bytes()
    try:
        image.seek(0)
    except (AttributeError, OSError):
        pass
    return image.read()


def reencoded(data: bytes) -> io.BytesIO:
    """The picture in ``data`` re-saved by Pillow in a form python-docx
    reads: PNG when it has transparency or was a PNG, otherwise an RGB (or
    greyscale) baseline JPEG with a JFIF header. Raises when Pillow cannot
    read it either."""
    from PIL import Image, ImageOps

    img = Image.open(io.BytesIO(data))
    img.load()
    source_mode = img.mode
    icc = img.info.get("icc_profile")
    # Re-saving drops the EXIF Orientation tag, so apply it to the pixels:
    # a photo taken upright stays upright.
    img = ImageOps.exif_transpose(img) or img
    has_alpha = img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info)
    kwargs: dict = {}
    dpi = img.info.get("dpi")
    if dpi:
        # python-docx sizes a picture without an explicit width from its dpi
        kwargs["dpi"] = tuple(int(round(float(v))) or 72 for v in dpi)
    if has_alpha or (img.format or "").upper() == "PNG":
        fmt = "PNG"
        if img.mode not in ("1", "L", "LA", "P", "RGB", "RGBA"):
            img = img.convert("RGBA")
    else:
        fmt = "JPEG"
        kwargs["quality"] = 90
        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
    if icc and source_mode not in ("CMYK", "YCbCr") and img.mode == source_mode:
        kwargs["icc_profile"] = icc          # keep an Adobe RGB photo's colours
    out = io.BytesIO()
    img.save(out, format=fmt, **kwargs)
    out.seek(0)
    return out


def add_picture(run, image: ImageSource, width=None, height=None):
    """``run.add_picture(image, width, height)``, retried with the picture
    re-encoded when python-docx does not accept the file as it is."""
    data = _read(image)
    try:
        return run.add_picture(io.BytesIO(data), width=width, height=height)
    except Exception as first:
        try:
            clean = reencoded(data)
            return run.add_picture(clean, width=width, height=height)
        except Exception as second:
            if hasattr(first, "add_note"):        # Python 3.11+: keep both reasons in the log
                first.add_note(f"re-encoded with Pillow: {type(second).__name__}: {second}")
            raise first from None
