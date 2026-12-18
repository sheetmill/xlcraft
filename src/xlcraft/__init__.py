"""Edit existing xlsx files as Excel makes the same edits.

What each edit does not concern is kept, and formula results are recomputed. Open a workbook
with :func:`open` (or make one with :func:`new`), edit its sheets, and :meth:`Workbook.save`
it::

    import xlcraft

    with xlcraft.open("report.xlsx") as workbook:
        sheet = workbook["Data"]
        sheet.insert_rows(8)
        sheet.set_formula("E8", "=SUM(B8:D8)")
        workbook.save()
"""

from __future__ import annotations

from xlformat import BuiltinFormat
from xlrecalc import Quirks

from xlcraft import cf, dv, filters
from xlcraft._chart_add import ChartSeries, DataLabels
from xlcraft._chart_extras import ErrorBars, Gradient, Trendline
from xlcraft._chart_view import ChartAxis, ChartSeriesView, ChartView
from xlcraft._errors import (
    EditError,
    EditNoticeWarning,
    Notice,
    RefusedError,
    UnsavedChangesWarning,
    UnsupportedError,
)
from xlcraft._page import HeaderFooter, Margins
from xlcraft._pivot_spec import (
    UNCHANGED,
    CalculatedItem,
    PivotField,
    PivotFilter,
    PivotGroup,
    PivotSort,
    PivotValue,
)
from xlcraft._pivot_view import PivotTableView
from xlcraft._read import (
    IndexedColor,
    ResolvedAlignment,
    ResolvedBorder,
    ResolvedFill,
    ResolvedFont,
    ResolvedFormat,
    ResolvedProtection,
    ResolvedSide,
)
from xlcraft._sheet import CellView, Sheet
from xlcraft._slicers import SlicerView, TimelineView
from xlcraft._sort import SortKey
from xlcraft._styles import Alignment, Border, Fill, Font, Protection, Side, ThemeColor
from xlcraft._workbook import SaveReport, Workbook, new, open  # noqa: A004 - as xlio.open

__version__ = "0.3.1"

__all__ = [
    "UNCHANGED",
    "Alignment",
    "Border",
    "BuiltinFormat",
    "CalculatedItem",
    "CellView",
    "ChartAxis",
    "ChartSeries",
    "ChartSeriesView",
    "ChartView",
    "DataLabels",
    "EditError",
    "EditNoticeWarning",
    "ErrorBars",
    "Fill",
    "Font",
    "Gradient",
    "HeaderFooter",
    "IndexedColor",
    "Margins",
    "Notice",
    "PivotField",
    "PivotFilter",
    "PivotGroup",
    "PivotSort",
    "PivotTableView",
    "PivotValue",
    "Protection",
    "Quirks",
    "RefusedError",
    "ResolvedAlignment",
    "ResolvedBorder",
    "ResolvedFill",
    "ResolvedFont",
    "ResolvedFormat",
    "ResolvedProtection",
    "ResolvedSide",
    "SaveReport",
    "Sheet",
    "Side",
    "SlicerView",
    "SortKey",
    "ThemeColor",
    "TimelineView",
    "Trendline",
    "UnsavedChangesWarning",
    "UnsupportedError",
    "Workbook",
    "__version__",
    "cf",
    "dv",
    "filters",
    "new",
    "open",
]
