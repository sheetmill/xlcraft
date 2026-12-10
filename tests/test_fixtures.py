"""Committed workbooks carry no personal data that Excel saves into a file."""

from __future__ import annotations

import re
import subprocess
import zipfile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SUFFIXES = (".xlsx", ".xlsm")
# Excel saves the folder a workbook was saved in (x15ac:absPath in xl/workbook.xml) and the user
# who saved it (cp:lastModifiedBy in docProps/core.xml); a cached CELL("filename") holds a path.
MARKERS = (b"absPath", b"lastModifiedBy", b"/Users/", b"C:\\Users\\", b"/home/")
# Elements of docProps/app.xml that name an organization or a person when filled in.
FILLED = re.compile(rb"<(Company|Manager)>[^<]+</")
# A workbook's creator, when written: the writer of a generated base, never a person.
CREATOR = re.compile(rb"<dc:creator>([^<]*)</dc:creator>")
CREATORS = {b"", b"openpyxl"}
# Notes and threaded comments name their authors: only the placeholder the captures use, or the
# id Excel gives a threaded comment's note (``tc={...}``), which names no one.
AUTHOR = re.compile(rb"<author>([^<]*)</author>|<person [^>]*displayName=\"([^\"]*)\"")
# made-up authors: ours, and those of the bases built by xlio's copy captures
AUTHORS = {b"Author", b"Ann", b"Bob", b"user"}
THREAD = re.compile(rb"tc=\{[0-9A-F-]{36}\}")


def documents() -> list[Path]:
    """Every committed workbook: the tracked ones, or under an sdist the files it holds."""
    try:
        listed = subprocess.run(
            ["git", "ls-files"], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout.split()
        files = [ROOT / name for name in listed]
    except (OSError, subprocess.CalledProcessError):
        files = [p for p in ROOT.rglob("*") if ".venv" not in p.parts]
    return sorted(p for p in files if p.suffix.lower() in SUFFIXES and p.is_file())


DOCUMENTS = documents()


def test_there_are_documents():
    assert DOCUMENTS


@pytest.mark.parametrize("path", DOCUMENTS, ids=lambda p: p.relative_to(ROOT).as_posix())
def test_no_personal_data(path):
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        assert "docProps/custom.xml" not in names, "custom document properties"
        for name in names:
            data = archive.read(name)
            for marker in MARKERS:
                assert marker not in data, f"{name} contains {marker.decode()}"
            assert not FILLED.search(data), f"{name} names a company or manager"
            for creator in CREATOR.findall(data):
                assert creator in CREATORS, f"{name}: creator {creator!r}"
            for a, b in AUTHOR.findall(data):
                author = a or b
                assert author in AUTHORS or THREAD.fullmatch(author), f"{name}: author {author!r}"
