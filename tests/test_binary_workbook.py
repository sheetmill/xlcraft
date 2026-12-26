"""A binary workbook (.xlsb) is refused in xlcraft's own words, with what works instead."""

import io
import zipfile
from typing import Any

import pytest
import xlio

import xlcraft

TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
MAIN = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"


def binary() -> io.BytesIO:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        z.writestr(
            "[Content_Types].xml",
            f'<Types xmlns="{TYPES}"><Default Extension="bin" '
            'ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/></Types>',
        )
        z.writestr(
            "_rels/.rels",
            f'<Relationships xmlns="{RELS}"><Relationship Id="rId1" Type="{MAIN}" '
            'Target="xl/workbook.bin"/></Relationships>',
        )
        z.writestr("xl/workbook.bin", b"\x83\x01\x00\x84\x01\x00")
    out.seek(0)
    return out


def test_a_binary_workbook_is_refused_with_what_works() -> None:
    with pytest.raises(xlio.PackageError) as caught:
        xlcraft.open(binary())
    assert str(caught.value) == (
        "a binary workbook (.xlsb), which xlcraft does not edit: save it as an Excel Workbook "
        "(.xlsx) in Excel first, then open that file"
    )


def test_a_format_xlcraft_does_not_know_is_refused_plainly(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    opened = xlio.open

    def newer(*args: Any, **options: Any) -> xlio.Workbook:
        book = opened(*args, **options)
        book.format = "other"  # type: ignore[assignment]
        return book

    monkeypatch.setattr(xlio, "open", newer)
    with pytest.raises(xlio.PackageError) as caught:
        xlcraft.open(binary())
    assert str(caught.value) == (
        "a workbook of the format 'other', which xlcraft does not edit: save it as an Excel "
        "Workbook (.xlsx) in Excel first, then open that file"
    )


def test_another_file_refused_keeps_its_own_message() -> None:
    with pytest.raises(xlio.PackageError) as caught:
        xlcraft.open(io.BytesIO(b"no package"))
    assert "xlsb" not in str(caught.value)
