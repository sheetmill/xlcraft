"""``add_pivot_table`` with each setting, against the tables Excel built holding them (xlio's
capture ``pivot_build_options``, Excel for Windows).

Each case's base (``tests/captures/xlio/files/pivot_build_options/<case>.base.xlsx``, the
workbook the job opened) gets the table through :meth:`xlcraft.Sheet.add_pivot_table`, its
setting given through xlcraft's public options (:data:`OPTIONS`: a :class:`xlcraft.PivotField` or
:class:`xlcraft.PivotValue`, or a table option); the cache, the table part and sheet ``Pivot``'s
cells come out as Excel's build (``<case>.before.xlsx``), read as xlio's own test reads them:
without the cache's id and revision ids, Excel's object-model build as the dialog writes it.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any

import pytest
from capture.pivot_import import records

import xlcraft
from xlcraft import PivotField, PivotSort, PivotValue

FILES = Path(__file__).parent / "captures" / "xlio" / "files" / "pivot_build_options"
_R, _P = "Region", "Product"
_NEST = {"rows": [_R, _P], "columns": []}
_TWO = [("Amount", "sum"), ("Units", "sum")]
_SUM = "Sum of Amount"


def _field(**given: Any) -> dict[str, Any]:
    """Region on the rows with ``given`` settings, Product under it."""
    return {"rows": [PivotField(_R, **given), _P], "columns": []}


def _value(**given: Any) -> dict[str, Any]:
    return {"values": [PivotValue("Amount", given.pop("function", "sum"), **given)]}


# case: the options beside xlio's build (Region on the rows, Product on the columns, Sum of
# Amount), as the capture's settings say them in xlcraft's words
OPTIONS: dict[str, dict[str, Any]] = {
    "tabular": {**_NEST, "form": "tabular"},
    "outline": {**_NEST, "form": "outline"},
    # the object model's RowGrand (Excel's "grand totals for rows") is the grand total column,
    # the file's colGrandTotals: xlcraft's column_grand_totals; ColumnGrand the grand total row
    "row_grand_off": {"column_grand_totals": False},
    "column_grand_off": {"row_grand_totals": False},
    "empty_text": {"empty_text": "-"},
    "empty_off": {"show_empty": False},
    "error_text": {"error_text": "N/A"},
    "merge": {**_NEST, "form": "tabular", "merge_labels": True},
    "style": {"style": "PivotStyleMedium9"},
    "values_rows": {"values": _TWO, "values_axis": "rows"},
    # the object model's Position counts from 1: first among the columns
    "values_first": {"values": _TWO, "values_position": 0},
    "page_one": {"columns": [], "pages": [PivotField(_P, page_items="Apple")]},
    "page_multi": {"columns": [], "pages": [PivotField(_P, page_items=["Apple", "Banana",
                                                                        "Cherry"])]},
    "subtotals_none": _field(subtotals=False),
    "subtotals_two": _field(subtotals=("sum", "average")),
    "subtotal_bottom": _field(subtotals_at="bottom"),
    "repeat_labels": {"form": "tabular", **_field(repeat_labels=True)},
    "blank_line": _field(blank_line=True),
    "show_all": _field(show_items_with_no_data=True),
    "caption": {"rows": [PivotField(_R, caption="Area")]},
    "sort_down": {"rows": [PivotField(_R, sort="descending")]},
    "sort_by_values": {"rows": [PivotField(_R, sort=PivotSort(_SUM, descending=True))]},
    "fn_product": _value(function="product"),
    "fn_count_nums": _value(function="count_numbers"),
    "fn_stdev": _value(function="stdev"),
    "fn_stdevp": _value(function="stdevp"),
    "fn_var": _value(function="var"),
    "fn_varp": _value(function="varp"),
    "fn_caption": _value(function="average", name="Avg"),
    "show_total": _value(show_as="percent_of_grand_total"),
    "show_previous": _value(show_as="difference_from", base_field=_R, base_item="previous"),
    "data_format": _value(number_format="0.00"),
    "source_format": {},
}  # fmt: skip


def _plain(rows: list[list[str]]) -> list[str]:
    out = []
    for row in rows:
        text = re.sub(r'\bcacheId="\d+"', 'cacheId="*"', "\t".join(row))
        text = re.sub(r'\sxr:uid="\{[^}]*\}"', "", text)
        text = re.sub(r'\bcreatedVersion="6"', 'createdVersion="8"', text)
        text = re.sub(r'<ext uri="\{DA1E1B2C[^"]*".*?</ext>', "", text)
        text = text.replace("yyyy\\-mm\\-dd", "yyyy-mm-dd")
        out.append(text)
    return out


def test_every_case_has_options():
    assert sorted(OPTIONS) == sorted(p.name.split(".")[0] for p in FILES.glob("*.before.xlsx"))


@pytest.mark.parametrize("case", sorted(OPTIONS))
def test_a_table_built_with_a_setting_as_excel_builds_it(tmp_path, case):
    path = tmp_path / "base.xlsx"
    shutil.copyfile(FILES / f"{case}.base.xlsx", path)
    given: dict[str, Any] = {"rows": [_R], "columns": [_P], "values": [("Amount", "sum")]}
    given |= OPTIONS[case]
    with xlcraft.open(path, platform="windows", author="user", on_notice="ignore") as book:
        book["Pivot"].add_pivot_table("Data!A1:D9", "A3", name="PT", **given)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = _plain(records((tmp_path / "out.xlsx").read_bytes()))
    excel = _plain(records((FILES / f"{case}.before.xlsx").read_bytes()))
    assert [r for r in ours if r.startswith("part")] == [r for r in excel if r.startswith("part")]
    assert [r for r in ours if r.startswith("cell")] == [r for r in excel if r.startswith("cell")]
