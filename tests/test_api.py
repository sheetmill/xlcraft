import dataclasses

import pytest

import xlcraft


def test_public_names():
    assert sorted(xlcraft.__all__) == sorted(
        [
            "UNCHANGED",
            "Alignment", "Border", "BuiltinFormat", "CalculatedItem", "CellView", "ChartAxis",
            "ChartSeries", "ChartSeriesView", "ChartView", "DataLabels", "EditError",
            "EditNoticeWarning", "ErrorBars", "Fill", "Font", "Gradient", "HeaderFooter",
            "IndexedColor", "Margins",
            "Notice", "Quirks", "ResolvedAlignment", "ResolvedBorder",
            "ResolvedFill", "ResolvedFont", "ResolvedFormat", "ResolvedProtection", "ResolvedSide",
            "PivotField", "PivotFilter", "PivotGroup", "PivotSort", "PivotTableView",
            "PivotValue", "Protection",
            "RefusedError", "Trendline",
            "SaveReport", "Sheet", "Side", "SlicerView",
    "SortKey", "ThemeColor",
    "TimelineView",
            "UnsavedChangesWarning", "UnsupportedError", "Workbook", "__version__", "cf", "dv",
            "filters", "new", "open",
        ]
    )  # fmt: skip
    for name in xlcraft.__all__:
        assert hasattr(xlcraft, name), name


def test_changes_default_to_unchanged():
    for spec in (xlcraft.Font, xlcraft.Fill, xlcraft.Border, xlcraft.Alignment, xlcraft.Protection):
        assert all(getattr(spec(), f.name) is None for f in dataclasses.fields(spec))


def test_changes_are_frozen():
    font = xlcraft.Font(bold=True)
    with pytest.raises(dataclasses.FrozenInstanceError):
        font.bold = False  # type: ignore[misc]


def test_refusals_are_edit_errors():
    error = xlcraft.RefusedError("rows.legacy_array", "no", sheet="Data", cells=("B2:B4",))
    assert isinstance(error, xlcraft.EditError)
    assert (error.code, error.sheet, error.cells, str(error)) == (
        "rows.legacy_array", "Data", ("B2:B4",), "no",
    )  # fmt: skip
    assert issubclass(xlcraft.UnsupportedError, xlcraft.EditError)
    assert issubclass(xlcraft.EditNoticeWarning, UserWarning)


def test_close_never_saves_and_the_with_block_closes():
    with xlcraft.Workbook() as workbook:
        assert workbook.notices == ()


def test_new_takes_the_author_and_edits(tmp_path):
    import zipfile

    with pytest.raises(ValueError, match="platform"):
        xlcraft.new(platform="linux")
    with xlcraft.new(author="A & B") as book:
        with pytest.raises(ValueError, match="path"):
            book.save()
        book["Sheet1"].enter("A1", "123456789012")
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        core = z.read("docProps/core.xml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert "<dc:creator>A &amp; B</dc:creator>" in core
    assert "<cp:lastModifiedBy>A &amp; B</cp:lastModifiedBy>" in core
    assert '<col min="1" max="1" width="12" bestFit="1" customWidth="1"/>' in sheet
