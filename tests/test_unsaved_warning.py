"""A ``with`` block that ends with edits never saved warns, as Excel asks before it closes one."""

from __future__ import annotations

import warnings
from collections.abc import Callable
from pathlib import Path

import pytest

import xlcraft


def _said(run: Callable[[], None]) -> list[type[Warning]]:
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        run()
    return [w.category for w in caught if issubclass(w.category, xlcraft.UnsavedChangesWarning)]


@pytest.fixture
def path(tmp_path: Path) -> Path:
    made = tmp_path / "a.xlsx"
    with xlcraft.new() as book:
        book["Sheet1"].set("A1", 1)
        book.save(made)
    return made


def test_edits_never_saved(path: Path) -> None:
    def run() -> None:
        with xlcraft.open(path) as book:
            book["Sheet1"].set("A2", 2)

    assert _said(run) == [xlcraft.UnsavedChangesWarning]
    with xlcraft.open(path) as book:  # nothing was saved for the caller
        assert book["Sheet1"].value("A2") is None


@pytest.mark.parametrize("edit", [
    lambda b: b["Sheet1"].set_column_width("B", 20),
    lambda b: b["Sheet1"].freeze_panes("B2"),
    lambda b: b.define_name("N", "=Sheet1!$A$1"),
    lambda b: b.create_sheet("Other"),
    lambda b: b["Sheet1"].merge_cells("D1:E1"),
])  # fmt: skip
def test_any_edit(path: Path, edit: Callable[[xlcraft.Workbook], object]) -> None:
    def run() -> None:
        with xlcraft.open(path) as book:
            edit(book)

    assert _said(run) == [xlcraft.UnsavedChangesWarning]


def test_saved_read_or_left_by_an_error(path: Path) -> None:
    def saved() -> None:
        with xlcraft.open(path) as book:
            book["Sheet1"].set("A2", 2)
            book.save()

    def read() -> None:
        with xlcraft.open(path) as book:
            book["Sheet1"].value("A1")

    def failed() -> None:
        try:
            with xlcraft.open(path) as book:
                book["Sheet1"].set("A3", 3)
                raise KeyError("the caller's own error")
        except KeyError:
            pass

    def closed() -> None:
        book = xlcraft.open(path)
        book["Sheet1"].set("A3", 3)
        book.close()

    for run in (saved, read, failed, closed):
        assert _said(run) == [], run.__name__


def test_an_edit_after_the_save(path: Path) -> None:
    def run() -> None:
        with xlcraft.open(path) as book:
            book.save()
            book["Sheet1"].set("A2", 2)

    assert _said(run) == [xlcraft.UnsavedChangesWarning]
