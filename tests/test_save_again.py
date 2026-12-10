"""Saving more than once, over the file a workbook was opened from."""

from __future__ import annotations

import os

import pytest

import xlcraft


def _file(path):
    with xlcraft.new(platform="windows") as book:
        book["Sheet1"].set("A1", 1)
        book.create_sheet("Kept").set("A1", "kept")
        book.save(path)


@pytest.mark.parametrize("relative", [False, True])
def test_saving_again_over_the_opened_file(tmp_path, monkeypatch, relative):
    monkeypatch.chdir(tmp_path)
    path = "book.xlsx" if relative else tmp_path / "book.xlsx"
    _file(path)
    with xlcraft.open(path) as book:
        for n in range(1, 5):
            book["Sheet1"].set(f"A{n}", "text of another length " * n)
            book.save()  # over the file
            with xlcraft.open(path) as again:
                assert again["Sheet1"].value(f"A{n}") == "text of another length " * n
                assert again["Kept"].value("A1") == "kept"


def test_a_save_elsewhere_between_two_over_the_file(tmp_path):
    path, other = tmp_path / "book.xlsx", tmp_path / "other.xlsx"
    _file(path)
    os.chmod(path, 0o640)
    with xlcraft.open(path) as book:
        for n, target in enumerate((other, path, other, path), start=1):
            book["Sheet1"].set("A1", "x" * n)
            book.save(target)
            with xlcraft.open(target) as again:
                assert again["Sheet1"].value("A1") == "x" * n
    if os.name == "posix":
        assert os.stat(path).st_mode & 0o777 == os.stat(other).st_mode & 0o777 == 0o640
