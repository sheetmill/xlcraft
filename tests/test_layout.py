import pytest

import xlcraft
from tests.workbooks import write


def test_merge_refuses_to_discard_values_unless_asked(tmp_path):
    with xlcraft.open(write(tmp_path / "in.xlsx", "")) as book:
        sheet = book["Data"]
        sheet.set_values("A1", [["top", "other"]])
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.merge_cells("A1:B1")
        assert (caught.value.code, caught.value.cells) == ("merge.discards_values", ("B1",))
        sheet.merge_cells("A1:B1", discard=True)
        assert sheet.values("A1:B1") == [["top", None]]
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.merge_cells("B1:C1")
        with pytest.raises(ValueError, match="more than one cell"):
            sheet.merge_cells("D4")
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.unmerge_cells("B1")
        sheet.merge_cells("B3:C3", center=True)
        assert sheet.cell_format("C3").alignment.horizontal == "center"


def test_sizes_are_checked_and_written(tmp_path):
    with xlcraft.open(write(tmp_path / "in.xlsx", "")) as book:
        sheet = book["Data"]
        with pytest.raises(ValueError, match="0 to 255"):
            sheet.set_column_width("B", 256)
        with pytest.raises(ValueError, match=r"409\.5"):
            sheet.set_row_height(2, 410)
        sheet.set_column_width((2, 3), 20)
        sheet.set_row_height("2:3", 20.1)  # as given (Excel for Windows saves 20.1 too)
        sheet.hide_columns("E")
        sheet.autofit_columns()  # an empty sheet: nothing to fit
        book.save(tmp_path / "out.xlsx")
    import zipfile

    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    assert '<col min="2" max="3" width="20.7109375" customWidth="1"/>' in xml
    assert 'ht="20.1" customHeight="1"' in xml
    assert 'hidden="1"' in xml


def test_refits_can_be_turned_off(tmp_path):
    import zipfile

    with xlcraft.open(write(tmp_path / "in.xlsx", ""), refit_columns=False) as book:
        book["Data"].enter("A1", "123456789012")
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        assert "<cols>" not in z.read("xl/worksheets/sheet1.xml").decode()


def test_a_typed_number_widens_its_column(tmp_path):
    """By xlformat's ``typed_width``, a minus narrower than a digit (its captures ``typed_*``)."""
    import xlio

    for text, width in (("123456789012", 12), ("1234567890", 11), ("-1234567890", 11.7109375)):
        with xlcraft.open(write(tmp_path / "in.xlsx", ""), platform="windows") as book:
            book["Data"].enter("A1", text)
            book.save(tmp_path / "out.xlsx")
        with xlio.open(tmp_path / "out.xlsx") as read:
            assert [c.raw_width for c in read["Data"].columns] == [str(width)]


@pytest.mark.parametrize(
    ("platform", "stored"),
    [("windows", ("13.28515625", "11.42578125")), ("mac", ("13.33203125", "11.5"))],
)
def test_default_column_width_as_excel_stores_it(tmp_path, platform, stored):
    import zipfile

    # xlio's capture sheet_format, Calibri 11: Default Width 12.5 and 10.7
    for width, expected in zip((12.5, 10.7), stored, strict=True):
        with xlcraft.open(write(tmp_path / "in.xlsx", ""), platform=platform) as book:
            book["Data"].set_default_column_width(width)
            book.save(tmp_path / "out.xlsx")
        with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
            assert f'defaultColWidth="{expected}"' in z.read("xl/worksheets/sheet1.xml").decode()
    with pytest.raises(ValueError, match="0 to 255"):
        xlcraft.open(write(tmp_path / "x.xlsx", ""))["Data"].set_default_column_width(-1)


def _height_rows(name: str) -> list[dict[str, str]]:
    from tests.test_captures import CAPTURES

    lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
    header, *rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return [dict(zip(header, row, strict=True)) for row in rows]


def _quarter_point(points: float) -> float:
    from decimal import ROUND_HALF_UP, Decimal

    return float((Decimal(repr(points)) * 4).quantize(Decimal(1), ROUND_HALF_UP) / 4)


@pytest.mark.parametrize(("platform", "prefix"), [("windows", "windows/row_heights")])
def test_row_heights_kept_as_excel_keeps_them(platform, prefix):
    from xlcraft._layout import file_height, stored_height

    def saved_again(ht: float) -> float:  # the ht Excel saves for a row it holds from ht
        if platform == "mac":
            return file_height(ht, platform)
        return stored_height(file_height(ht, platform), platform)

    # Set: a height given to a row is saved as Excel saves it, and held as Excel reports it.
    rows = _height_rows(f"{prefix}_set.tsv")
    assert len(rows) == 932
    for case in rows:
        saved = stored_height(float(case["asked"]), platform)
        assert saved == float(case["saved_ht"]), case
        assert _quarter_point(file_height(saved, platform)) == float(case["read_back"]), case
    # File: each stored value with Excel's reading of that same value. Rows 1-932 store the
    # heights above as given; rows 1001-1932 the values Excel saves for them, kept as they are.
    rows = _height_rows(f"{prefix}_file.tsv")
    assert len(rows) == 1864
    for case in rows:
        ht = float(case["stored_ht"])
        assert _quarter_point(file_height(ht, platform)) == float(case["read_back"]), case
        assert saved_again(ht) == float(case["resaved_ht"]), case
        if int(case["row"]) > 1000:
            assert float(case["resaved_ht"]) == ht, case
    assert file_height(10.04, platform) == {"windows": 9.9375, "mac": 10.0}[platform]
    assert stored_height(22.3, platform) == {"windows": 22.35, "mac": 22.25}[platform]
