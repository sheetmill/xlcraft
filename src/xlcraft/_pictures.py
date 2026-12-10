"""Pictures: the image a caller gives, and the size Excel gives it when it inserts it.

The size is a value, so it follows the workbook's platform (captures ``picture_add`` in xlio,
both platforms, and ``picture_dialog`` here, Excel for Mac's Insert > Pictures):

- Windows: a raster picture follows its resolution as stored (a JPEG's EXIF resolution first, a
  PNG's ``pHYs`` unrounded), 96 dpi when it gives none, to the nearest EMU; an EMF is its frame
  in its device's pixels, floored, plus one, at 96 an inch; a WMF its own inches (Excel's size
  follows the screen's reported resolution, which differs between machines).
- Mac: a raster picture follows its resolution in whole dpi (a JPEG's EXIF resolution, else its
  JFIF density in dots an inch; a PNG's ``pHYs``; a TIFF's resolution), 144 dpi when it gives
  none (a GIF, a PNG without ``pHYs``, a JPEG whose density has no units); an EMF is one point
  a pixel of the same frame; a placeable WMF is its units through its units an inch. Each side
  is floored to whole points.
"""

from __future__ import annotations

import math
import os
import struct
from fractions import Fraction
from pathlib import Path

import xlio.edit

from xlcraft._layout import _platform_name
from xlcraft._refs import PlatformName

EMU_PER_POINT = 12700
EMU_PER_PIXEL = 9525  # at 96 pixels an inch
# The resolution Excel gives a raster picture that states none (capture picture_dialog).
_MAC_DEFAULT_DPI = 144
_WINDOWS_DEFAULT_DPI = 96
# Excel's Insert Picture dialog marks a raster picture for print (``cstate="print"``) when its
# pixels over the size it is shown at come to this many an inch or more, across or down (captures
# picture_dpi, picture_routes, picture_marks, picture_bands and picture_edges in xlio, both
# platforms): Windows shows a picture at its file's resolution, the Mac at whole points, cut.
_PRINT_FROM_PPI = 220.5


def _single(value: float) -> float:
    """``value`` in single precision."""
    return float(struct.unpack("f", struct.pack("f", value))[0])


def print_mark(data: bytes, platform: PlatformName) -> bool:
    """Whether Excel's dialog marks the picture for print on ``platform``.

    It does when the picture's pixels over the size it is shown at come to 220.5 an inch or more,
    across or down. Excel then stores a copy resampled to about 220 ppi (a JPEG or a smaller
    PNG) where that is smaller than the file given; xlcraft keeps the bytes as given, a documented
    deviation.
    """
    if _metafile(data) is not None:
        return False
    width, height, _, _ = xlio.edit.image_size(data)
    cx, cy = natural_size(data, platform)
    return max(width * 914400 / cx, height * 914400 / cy) >= _PRINT_FROM_PPI


# The largest image read; Excel's own limit on an inserted picture is not captured.
MAX_IMAGE_BYTES = 64 * 1024 * 1024


def read_image(image: str | os.PathLike[str] | bytes) -> bytes:
    """The image's bytes: ``image`` itself, or the file it names."""
    if isinstance(image, bytes | bytearray | memoryview):
        data = bytes(image)
    elif isinstance(image, str | os.PathLike):
        path = Path(image)
        if path.stat().st_size > MAX_IMAGE_BYTES:
            raise ValueError(f"{path} is larger than {MAX_IMAGE_BYTES} bytes")
        data = path.read_bytes()
    else:
        raise TypeError(f"an image is a path or bytes, not {type(image).__name__}")
    if len(data) > MAX_IMAGE_BYTES:
        raise ValueError(f"an image larger than {MAX_IMAGE_BYTES} bytes")
    return data


def _floor_points(value: Fraction) -> int:
    return math.floor(value) * EMU_PER_POINT


def _emf_frame(data: bytes) -> tuple[int, int]:
    """An EMF's frame in its device's pixels, each side floored, plus one, as Excel sizes it."""
    left, top, right, bottom = struct.unpack("<4i", data[24:40])  # rclFrame, 0.01 mm
    dx, dy, mx, my = struct.unpack("<4i", data[72:88])  # szlDevice (pixels), szlMillimeters
    if min(dx, dy, mx, my) <= 0:
        raise ValueError("an EMF whose header gives no device size")
    across = Fraction(right - left, 100) * Fraction(dx, mx)
    down = Fraction(bottom - top, 100) * Fraction(dy, my)
    return math.floor(across) + 1, math.floor(down) + 1


def _metafile(data: bytes) -> str | None:
    """``"emf"`` or ``"wmf"`` for a metafile, ``None`` for a raster picture."""
    if data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
        return "emf"
    if data[:4] == b"\xd7\xcd\xc6\x9a" or (
        data[:2] in (b"\x01\x00", b"\x02\x00") and data[2:4] == b"\x09\x00"
    ):
        return "wmf"
    return None


def _exif_dpi(data: bytes) -> tuple[float, float] | None:
    """A JPEG's EXIF resolution (``XResolution``, ``YResolution``) in dpi, or ``None``.

    Excel for Mac takes it over the JFIF density (capture ``picture_dialog``).
    """
    if not data.startswith(b"\xff\xd8"):
        return None
    at = 2
    while at + 4 <= len(data) and data[at] == 0xFF:
        marker = data[at + 1]
        length = int.from_bytes(data[at + 2 : at + 4], "big")
        if marker == 0xDA:
            return None
        body = data[at + 4 : at + 2 + length]
        if marker == 0xE1 and body.startswith(b"Exif\x00\x00"):
            return _tiff_resolution(body[6:])
        at += 2 + length
    return None


def _tiff_resolution(tiff: bytes) -> tuple[float, float] | None:
    """The resolution a TIFF header's first directory gives, in dpi, or ``None``."""
    try:
        order = {b"II": "<", b"MM": ">"}[tiff[:2]]
        (first,) = struct.unpack(order + "I", tiff[4:8])
        (count,) = struct.unpack(order + "H", tiff[first : first + 2])
        found: dict[int, float] = {}
        for k in range(count):
            entry = tiff[first + 2 + 12 * k : first + 14 + 12 * k]
            tag, kind, _, value = struct.unpack(order + "HHI4s", entry)
            if tag in (0x11A, 0x11B) and kind == 5:  # a rational, held at the offset
                (offset,) = struct.unpack(order + "I", value)
                top, bottom = struct.unpack(order + "II", tiff[offset : offset + 8])
                if bottom:
                    found[tag] = top / bottom
            elif tag == 0x128 and kind == 3:
                found[tag] = struct.unpack(order + "H", value[:2])[0]
    except (KeyError, struct.error):
        return None
    if 0x11A not in found or 0x11B not in found or found.get(0x128, 2) not in (2, 3):
        return None
    scale = 2.54 if found.get(0x128, 2) == 3 else 1.0  # per centimeter
    return found[0x11A] * scale, found[0x11B] * scale


def natural_size(data: bytes, platform: PlatformName) -> tuple[int, int]:
    """The picture's width and height in EMUs as Excel inserts it on ``platform``.

    Raises:
        ValueError: Not a picture xlcraft inserts (PNG, GIF, JPEG, TIFF, EMF, placeable WMF), or
            one whose header is cut short.
    """
    kind = _metafile(data)
    width, height, dpi_x, dpi_y = xlio.edit.image_size(data)  # refuses what xlio does not write
    exif = _exif_dpi(data)
    if exif is not None:
        dpi_x, dpi_y = exif
    if _platform_name(platform) == "windows":
        if kind == "wmf":
            # Excel sizes it through the screen's reported resolution, which differs between
            # machines (capture wmf_sweep); xlcraft takes the file's own inches
            inch_w = Fraction(dpi_x or 1440)
            return round(Fraction(width) * 914400 / inch_w), round(
                Fraction(height) * 914400 / inch_w
            )
        if kind == "emf":  # its frame's pixels, at 96 an inch
            across_px, down_px = _emf_frame(data)
            return across_px * EMU_PER_PIXEL, down_px * EMU_PER_PIXEL
        # a raster at its resolution as stored, 96 dpi without one; no whole dpi, no whole points
        across_w, down_w = dpi_x or _WINDOWS_DEFAULT_DPI, dpi_y or _WINDOWS_DEFAULT_DPI
        # the resolution in single precision, as Excel holds it: 40 pixels at a PNG's 2835 a
        # meter are 507936 EMUs, not 507937 (capture picture_dialog, Windows)
        return round(width * 914400 / _single(across_w)), round(height * 914400 / _single(down_w))
    if kind == "emf":  # a point a pixel of its frame
        across_px, down_px = _emf_frame(data)
        return across_px * EMU_PER_POINT, down_px * EMU_PER_POINT
    if kind == "wmf":
        inch = Fraction(dpi_x or 1440)  # a placeable header always gives its units an inch
        return _floor_points(Fraction(width) * 72 / inch), _floor_points(
            Fraction(height) * 72 / inch
        )
    # a resolution in whole dpi: a PNG's 2835 pixels a meter (72.009 dpi) is 72 (40 pixels make
    # 40 points, not 39)
    across = Fraction(round(dpi_x) if dpi_x else _MAC_DEFAULT_DPI)
    down = Fraction(round(dpi_y) if dpi_y else _MAC_DEFAULT_DPI)
    # at least a point: what Excel makes of a picture of less is not captured
    return (
        max(_floor_points(Fraction(width) * 72 / across), EMU_PER_POINT),
        max(_floor_points(Fraction(height) * 72 / down), EMU_PER_POINT),
    )


def fitted(natural: tuple[int, int], width: float | None, height: float | None) -> tuple[int, int]:
    """The size in EMUs for ``width`` and ``height`` in points; one alone keeps the aspect ratio."""
    cx, cy = natural
    for value in (width, height):
        if value is not None and (
            isinstance(value, bool) or not isinstance(value, int | float) or not value > 0
        ):
            raise ValueError(f"a picture's width and height are positive points, not {value!r}")
    if width is not None and height is not None:
        return round(width * EMU_PER_POINT), round(height * EMU_PER_POINT)
    if width is not None:
        new = round(width * EMU_PER_POINT)
        return new, round(cy * new / cx) if cx else 0
    if height is not None:
        new = round(height * EMU_PER_POINT)
        return round(cx * new / cy) if cy else 0, new
    return cx, cy
