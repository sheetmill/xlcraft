"""Pictures: the size Excel gives a picture it inserts, on each platform, and the refusals."""

from __future__ import annotations

import struct
import zlib
from pathlib import Path

import pytest

import xlcraft
from xlcraft._pictures import fitted, natural_size, print_mark

ROOT = Path(__file__).resolve().parents[1]
INPUTS = ROOT / "capture" / "pictures"
CAPTURE = ROOT / "tests" / "captures" / "picture_dialog_mac.tsv"
# Excel for Mac marks these for print (shown at 220.5 ppi or more at whole points); xlcraft keeps
# their bytes, a documented deviation
PRINT = {"jpeg_220", "jpeg_300", "png_300", "tiff_300"}  # marked by Excel for Mac


def _mac_records(path: Path = CAPTURE) -> dict[str, dict[str, str]]:
    out: dict[str, dict[str, str]] = {}
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            case, key, value = line.split("\t")
            out.setdefault(case, {})[key] = value
    return out


MAC = _mac_records()


@pytest.mark.parametrize("case", sorted(MAC))
def test_mac_sizes_are_excels(case):
    record = MAC[case]
    data = (INPUTS / record["input"].split()[0]).read_bytes()
    cx, cy = (int(n) for n in record["ext"].split())
    assert natural_size(data, "mac") == (cx, cy)
    assert record["anchor"] == 'twoCellAnchor editAs="oneCell"'


def test_every_capture_case_is_checked():
    assert len(MAC) == 24
    assert set(MAC) >= PRINT


WINDOWS_CAPTURE = ROOT / "tests" / "captures" / "windows" / "picture_dialog.tsv"
WINDOWS = _mac_records(WINDOWS_CAPTURE)
# Marked by Excel for Windows
WINDOWS_PRINT = {"jpeg_300", "png_300", "tiff_300"}


@pytest.mark.parametrize("case", sorted(WINDOWS))
def test_windows_sizes_are_excels(case):
    record = WINDOWS[case]
    data = (INPUTS / record["input"].split()[0]).read_bytes()
    if case.startswith("wmf"):  # Excel's size follows the screen; xlcraft takes the file's inches
        if case == "wmf_plain":  # no placeable header: no inches
            with pytest.raises(ValueError, match="placeable"):
                natural_size(data, "windows")
            return
        left, top, right, bottom, inch = struct.unpack("<hhhhH", data[6:16])
        assert natural_size(data, "windows") == (
            round((right - left) * 914400 / inch),
            round((bottom - top) * 914400 / inch),
        )
        return
    cx, cy = (int(n) for n in record["ext"].split())
    assert natural_size(data, "windows") == (cx, cy)


def test_inserted_pictures_are_excels_on_windows(tmp_path):
    """The Windows job's pictures, each at its cell of a new workbook, in order."""
    from capture.picture_dialog import CASES, CELLS, WMF_CASES, pictures

    out = tmp_path / "pictures.xlsx"
    with xlcraft.new(platform="windows") as book:
        for case, file in {**CASES, **WMF_CASES}.items():
            if not case.startswith("wmf"):  # a WMF: its own inches, xlcraft's choice
                book["Sheet1"].insert_picture(CELLS[case], INPUTS / file)
        book.save(out)
    ours = pictures(out)
    checked = 0
    for case, got_lines in ours.items():
        got = dict(line.split("\t", 1) for line in got_lines)
        want = WINDOWS[case]
        assert (got["marks"], got["ext"], got["cstate"]) == (
            want["marks"],
            want["ext"],
            want["cstate"],
        ), case
        checked += 1
    assert checked == 22


def test_a_size_given_in_points_keeps_the_aspect_ratio_for_the_other_side():
    assert fitted((381000, 190500), None, None) == (381000, 190500)
    assert fitted((381000, 190500), 60, None) == (762000, 381000)
    assert fitted((381000, 190500), None, 7.5) == (190500, 95250)
    assert fitted((381000, 190500), 10, 10) == (127000, 127000)
    for bad in (0, -1, True, "5"):
        with pytest.raises(ValueError, match="positive points"):
            fitted((381000, 190500), bad, None)


def _png(width: int, height: int, per_meter: int | None = None) -> bytes:
    """A PNG of ``width`` by ``height`` pixels, at ``per_meter`` pixels a meter if given."""

    def chunk(kind: bytes, body: bytes) -> bytes:
        return (
            struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))
        )

    header = struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0)
    phys = (
        b"" if per_meter is None else chunk(b"pHYs", struct.pack(">IIB", per_meter, per_meter, 1))
    )
    pixels = zlib.compress(b"".join(b"\0" + b"\xff" * width for _ in range(height)))
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", header)
        + phys
        + chunk(b"IDAT", pixels)
        + chunk(b"IEND", b"")
    )


def test_a_png_without_a_resolution_is_half_its_pixels_in_whole_points_on_the_mac():
    """Excel for Mac's Insert dialog: 107 by 31 pixels are 53 by 15 points (capture
    ``picture_dialog`` in xlformat)."""
    assert natural_size(_png(107, 31), "mac") == (53 * 12700, 15 * 12700)
    assert not print_mark(_png(107, 31), "mac")


def test_the_print_mark_starts_at_220_5_ppi_as_shown():
    """Windows shows a picture at its own resolution: 8677 pixels a meter (220.4 ppi) is not
    marked, 8685 (220.6) is (xlio's rule, from its picture captures)."""
    assert not print_mark(_png(400, 400, 8677), "windows")
    assert print_mark(_png(400, 400, 8685), "windows")


def test_other_images_are_refused():
    for data in (b"BM" + bytes(60), b"RIFF\x00\x00\x00\x00WEBPVP8L", b"<svg/>", b""):
        with pytest.raises(ValueError):  # noqa: PT011 (xlio's messages)
            natural_size(data, "windows")


def test_a_picture_keeps_its_text_and_a_marked_one_its_bytes(tmp_path):
    import zipfile

    book = xlcraft.new(platform="mac")
    name = book["Sheet1"].insert_picture("B2", INPUTS / "png_72.png", alt_text="logo")
    assert name == "Picture 2"
    assert book["Sheet1"].insert_picture("D2", INPUTS / "jpeg_300.jpg") == "Picture 4"
    out = tmp_path / "out.xlsx"
    book.save(out)
    with zipfile.ZipFile(out) as z:
        drawing = z.read("xl/drawings/drawing1.xml").decode()
        (jpeg_part,) = [n for n in z.namelist() if n.startswith("xl/media/") and "jp" in n]
        jpeg = z.read(jpeg_part)
    assert 'descr="logo"' in drawing
    assert drawing.count('cstate="print"') == 1
    # the known deviation: Excel for Mac stores this JPEG re-encoded; xlcraft keeps its bytes
    assert jpeg == (INPUTS / "jpeg_300.jpg").read_bytes()


def test_inserted_pictures_are_excels_on_the_mac(tmp_path):
    """Capture picture_dialog: each picture at its cell of Excel's new workbook, in order."""
    from capture.picture_dialog import CASES, CELLS, pictures

    out = tmp_path / "pictures.xlsx"
    names = {}
    base = ROOT / "tests" / "captures" / "new_workbook_mac.xlsx"
    with xlcraft.open(base, platform="mac") as book:
        sheet = book[book.sheets[0].name]
        for case, file in CASES.items():
            names[case] = sheet.insert_picture(CELLS[case], INPUTS / file)
        book.save(out)
    ours = pictures(out)
    checked = 0
    for case in CASES:
        record = MAC[case]
        got = dict(line.split("\t", 1) for line in ours[case])
        assert got["anchor"] == record["anchor"], case
        assert got["marks"] == record["marks"], case
        assert got["ext"] == record["ext"], case
        assert got["cstate"] == record["cstate"], case
        assert f'name="{names[case]}"' in record["cNvPr"], case
        checked += 1
    assert checked == 24


@pytest.mark.parametrize(
    ("platform", "case"),
    [("mac", c) for c in sorted(MAC)] + [("windows", c) for c in sorted(WINDOWS)],
)
def test_pictures_are_marked_for_print_as_excel_marks_them(platform, case):
    record = (MAC if platform == "mac" else WINDOWS)[case]
    data = (INPUTS / record["input"].split()[0]).read_bytes()
    if case == "wmf_plain":
        return  # no placeable header: refused
    assert print_mark(data, platform) == (record["cstate"] == "print"), case
