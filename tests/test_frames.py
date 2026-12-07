"""Data frames written as pandas' ``to_excel`` writes them, checked against pandas itself.

pandas (3.1) writes the reference through its openpyxl engine; each cell's value and number
format must be the same in xlcraft's output.
"""

from __future__ import annotations

import datetime as dt
import decimal
import zipfile

import openpyxl
import pandas as pd
import polars as pl
import pytest

import xlcraft


def _frame() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "i": [1, 2, 3],
            "f": [1.5, float("nan"), float("inf")],
            "b": [True, False, True],
            "s": ["x", None, "y"],
            "d": [dt.date(2024, 1, 2), dt.date(2024, 1, 3), None],
            "t": pd.to_datetime(["2024-01-02 03:04:05", None, "2024-01-02 00:00:00"]),
            "td": pd.to_timedelta(["1 day", "2h", None]),
            "tm": [dt.time(1, 2), dt.time(3, 4), None],
            "dec": [decimal.Decimal("1.1"), None, decimal.Decimal("2")],
            "cat": pd.Categorical(["a", "b", "a"]),
            "ni": pd.array([1, None, 3], dtype="Int64"),
            "neg": [float("-inf"), 0.0, -2.5],
            7: ["seven", "", "x"],
        },
        index=pd.Index(["r1", "r2", "r3"], name="key"),
    )


def _cells(path, sheet: str) -> dict[str, tuple[object, str]]:
    book = openpyxl.load_workbook(path)
    out = {}
    for row in book[sheet].iter_rows():
        for c in row:
            if c.value is not None and c.value != "":
                out[c.coordinate] = (c.value, c.number_format if c.is_date or
                                     c.number_format != "General" else "General")  # fmt: skip
    return out


@pytest.mark.parametrize(
    ("index", "header", "startrow", "startcol"),
    [(True, True, 0, 0), (False, True, 0, 0), (True, False, 2, 1), (False, False, 5, 3)],
)
def test_cells_are_those_pandas_writes(tmp_path, index, header, startrow, startcol):
    frame = _frame()
    reference = tmp_path / "pandas.xlsx"
    frame.to_excel(
        reference, sheet_name="Data", index=index, header=header, startrow=startrow,
        startcol=startcol,
    )  # fmt: skip
    ours = tmp_path / "ours.xlsx"
    with xlcraft.new() as book:
        book.write_dataframe(
            frame, "Data", index=index, header=header, startrow=startrow, startcol=startcol
        )
        book.save(ours)
    assert _cells(ours, "Data") == _cells(reference, "Data")


def test_an_unnamed_index_leaves_the_corner_empty(tmp_path):
    frame = pd.DataFrame({"a": [1, 2]})
    reference, ours = tmp_path / "pandas.xlsx", tmp_path / "ours.xlsx"
    frame.to_excel(reference, sheet_name="Data")
    with xlcraft.new() as book:
        book.write_dataframe(frame, "Data")
        book.save(ours)
    assert _cells(ours, "Data") == _cells(reference, "Data")
    assert "A1" not in _cells(ours, "Data")


def test_a_text_starting_with_equals_stays_a_text(tmp_path):
    """pandas' engines store it as a formula; xlcraft's values are values, as ``set`` stores."""
    ours = tmp_path / "ours.xlsx"
    with xlcraft.new() as book:
        book["Sheet1"].write_dataframe(pd.DataFrame({"s": ["=1+1"]}), index=False)
        book.save(ours)
    with zipfile.ZipFile(ours) as z:
        assert b"<f>" not in z.read("xl/worksheets/sheet1.xml")
    with xlcraft.open(ours) as again:
        assert again["Sheet1"].values("A2") == [["=1+1"]]


def test_a_polars_frame_is_written_as_pandas_writes_it_without_an_index(tmp_path):
    data = {"a": [1, 2], "b": ["x", None], "d": [dt.date(2024, 1, 2), None]}
    reference, ours = tmp_path / "pandas.xlsx", tmp_path / "ours.xlsx"
    pd.DataFrame(data).to_excel(reference, sheet_name="Data", index=False)
    with xlcraft.new() as book:
        book.write_dataframe(pl.DataFrame(data), "Data")
        book.save(ours)
    assert _cells(ours, "Data") == _cells(reference, "Data")


def test_a_frame_the_helper_does_not_take_is_refused():
    with xlcraft.new() as book:
        frame = pd.DataFrame({"a": [1]}, index=pd.MultiIndex.from_tuples([("x", 1)]))
        with pytest.raises(xlcraft.UnsupportedError) as e:
            book.write_dataframe(frame, "Data")
        assert e.value.code == "frame.multi_index"
        assert [t.name for t in book.sheets] == ["Sheet1"]
        with pytest.raises(TypeError):
            book["Sheet1"].write_dataframe([[1, 2]])
        zoned = pd.DataFrame({"t": pd.to_datetime(["2024-01-02"]).tz_localize("UTC")})
        with pytest.raises(ValueError, match="time"):
            book["Sheet1"].write_dataframe(zoned)
        assert book["Sheet1"].values("A1:B2") == [[None, None], [None, None]]


def _existing(path) -> None:
    with xlcraft.new() as book:
        data = book.create_sheet("Data")
        data.set("C9", "kept")
        data.format("C9", font=xlcraft.Font(bold=True))
        book["Sheet1"].set_formula("A1", "=Data!A2")
        book.save(path)


@pytest.mark.parametrize("mode", ["error", "new", "replace", "overlay"])
def test_an_existing_sheet_as_pandas_append_mode_treats_it(tmp_path, mode):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _existing(base)
    frame = pd.DataFrame({"a": [5, 6]})
    with xlcraft.open(base) as book:
        if mode == "error":
            with pytest.raises(ValueError, match="already exists"):
                book.write_dataframe(frame, "data", if_sheet_exists=mode)
            return
        book.write_dataframe(frame, "data", if_sheet_exists=mode, index=False)
        book.save(out)
    with xlcraft.open(out) as again:
        if mode == "new":
            assert [t.name for t in again.sheets] == ["Sheet1", "Data", "data1"]
            assert again["data1"].values("A1:A3") == [["a"], [5], [6]]
            assert again["Sheet1"].values("A1") == [[0]]
            return
        assert [t.name for t in again.sheets] == ["Sheet1", "Data"]
        assert again["Data"].values("A1:A3") == [["a"], [5], [6]]
        # a formula naming the sheet keeps reading it: the sheet was not deleted
        assert again["Sheet1"].cells("A1")[0][0].formula == "=Data!A2"
        assert again["Sheet1"].values("A1") == [[5]]
        kept = again["Data"].values("C9") == [["kept"]]
        assert kept == (mode == "overlay")
        assert again["Data"].cell_format("C9").font.bold == (mode == "overlay")


def test_a_new_sheet_goes_last_and_the_active_sheet_stays(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _existing(base)
    active = openpyxl.load_workbook(base).active.title
    with xlcraft.open(base) as book:
        book.write_dataframe(pd.DataFrame({"a": [1]}), "Fresh")
        assert book.sheets[-1].name == "Fresh"
        book.save(out)
    assert openpyxl.load_workbook(out).active.title == active


@pytest.mark.parametrize(
    "options",
    [
        {"na_rep": "-"},
        {"na_rep": "n/a", "inf_rep": "INF"},
        {"index_label": "Row"},
        {"index_label": "Row", "header": False},
        {"columns": ["s", "i", "neg"]},
        {"columns": ["d", 7], "index": False, "na_rep": "?"},
    ],
    ids=str,
)
def test_the_to_excel_keywords_are_those_pandas_writes(tmp_path, options):
    frame = _frame()
    reference, ours = tmp_path / "pandas.xlsx", tmp_path / "ours.xlsx"
    frame.to_excel(reference, sheet_name="Data", **options)
    with xlcraft.new() as book:
        book.write_dataframe(frame, "Data", **options)
        book.save(ours)
    assert _cells(ours, "Data") == _cells(reference, "Data")


def test_an_unnamed_index_without_a_label_stays_empty_with_na_rep(tmp_path):
    frame = pd.DataFrame({"a": [1.0, None]})
    reference, ours = tmp_path / "pandas.xlsx", tmp_path / "ours.xlsx"
    frame.to_excel(reference, sheet_name="Data", na_rep="-")
    with xlcraft.new() as book:
        book.write_dataframe(frame, "Data", na_rep="-")
        book.save(ours)
    assert _cells(ours, "Data") == _cells(reference, "Data")
    assert "A1" not in _cells(ours, "Data")


def test_columns_the_frame_lacks_are_refused_as_pandas_refuses_them():
    with xlcraft.new() as book:
        with pytest.raises(KeyError):
            book.write_dataframe(_frame(), "Data", columns=["i", "nope"])
        assert [t.name for t in book.sheets] == ["Sheet1"]


def test_a_polars_frame_takes_columns_and_na_rep(tmp_path):
    data = {"a": [1, None], "b": ["x", None]}
    reference, ours = tmp_path / "pandas.xlsx", tmp_path / "ours.xlsx"
    pd.DataFrame(data).to_excel(
        reference, sheet_name="Data", index=False, columns=["b", "a"], na_rep="-"
    )
    with xlcraft.new() as book:
        book.write_dataframe(pl.DataFrame(data), "Data", columns=["b", "a"], na_rep="-")
        book.save(ours)
    assert _cells(ours, "Data") == _cells(reference, "Data")
