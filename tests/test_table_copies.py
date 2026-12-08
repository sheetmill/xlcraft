"""Tables copied with their cells, named as Excel names them (capture ``table_copy_names``)."""

from __future__ import annotations

from pathlib import Path

import pytest
from capture import table_copy_names as tcn
from capture import table_copy_repeat as tcr

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
CASES = [c for c in tcn.CASES if c != "digit_end"]  # T1 is a cell's address: Excel refuses it


def _excel_root(path: Path) -> None:
    """The base with ``xmlns:r`` declared on each sheet's root, as Excel writes it (openpyxl
    declares it on ``tablePart`` alone, where xlio's ``copy_table`` does not find it yet)."""
    import zipfile

    with zipfile.ZipFile(path) as src:
        parts = {i: src.read(i) for i in src.infolist()}
    with zipfile.ZipFile(path, "w") as dst:
        for info, body in parts.items():
            if info.filename.startswith("xl/worksheets/sheet") and b" xmlns:r=" not in body[:400]:
                body = body.replace(
                    b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
                    b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                    b'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
                    1,
                )
            dst.writestr(info, body)


def _captured(platform: str, case: str) -> list[str]:
    path = (CAPTURES / "windows" / "table_copy_names.tsv" if platform == "windows"
            else CAPTURES / "table_copy_names_mac.tsv")  # fmt: skip
    return [
        line.split("\t", 2)[2]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith(f"{case}\ttable\t")
    ]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_copied_tables_are_named_as_excel_names_them(
    tmp_path: Path, case: str, platform: str
) -> None:
    tables, copies = tcn.CASES[case]
    base = tmp_path / "base.xlsx"
    tcn.base(base, tables)
    _excel_root(base)
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, platform=platform) as book:
        for source, dest in copies:
            sheet, ref = source.split("!")
            book[sheet].copy_range(ref, dest)
        book.save(out)
    assert sorted(tcn.tables(out)) == sorted(_captured(platform, case))


@pytest.mark.parametrize("case", list(tcr.CASES))
def test_a_table_pasted_onto_several_of_its_sizes_is_refused(tmp_path: Path, case: str) -> None:
    """Excel refuses it on both platforms (capture ``table_copy_repeat``): nothing changes."""
    for platform in ("windows", "mac"):
        path = CAPTURES / "windows" / "table_copy_repeat.tsv"
        if platform == "mac":
            path = CAPTURES / "table_copy_repeat_mac.tsv"
        status = next(
            line.split("\t")[2]
            for line in path.read_text(encoding="utf-8").splitlines()
            if line.startswith(f"{case}\tstatus\t")
        )
        assert status != "ok", platform
    base = tmp_path / "base.xlsx"
    tcr.base(base, tcr.TABLES)
    _excel_root(base)
    with xlcraft.open(base) as book:
        with pytest.raises(xlcraft.RefusedError) as caught:
            book["Data"].copy_range("A1:B3", tcr.CASES[case])
        assert caught.value.code == "copy.table_repeated"
        book.save(tmp_path / "out.xlsx")
    assert tcr.tables(tmp_path / "out.xlsx") == ["Data\t1\tSales\tA1:B3"]
    assert tcr.cells(tmp_path / "out.xlsx") == tcr.cells(base)
