"""Committed files, those inside the archives of workbooks too, carry no personal data and no
control bytes: Excel saves the account it runs under, and folders, into a file."""

from __future__ import annotations

import io
import lzma
import re
import subprocess
import zipfile
from pathlib import Path

import pytest
from capture import archives

ROOT = Path(__file__).resolve().parents[1]
SUFFIXES = (".xlsx", ".xlsm")
ARCHIVE = ".tar.xz"
BINARY = (
    *SUFFIXES,
    ".xz",
    ".gz",
    ".png",
    ".jpg",
    ".jpeg",
    ".gif",
    ".tiff",
    ".bmp",
    ".emf",
    ".wmf",
    ".bin",
)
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
# The account that last refreshed a pivot cache, which ``capture.archives`` writes as ``user``.
REFRESHED = re.compile(rb"""\brefreshedBy\s*=\s*("[^"]*"|'[^']*')""")
HOME = re.compile(rb"(?:/Users/|/home/|[A-Za-z]:\\+Users\\+)(?!\W)[\w.-]+")
CONTROL = re.compile(rb"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
THREAD = re.compile(rb"tc=\{[0-9A-F-]{36}\}")


def committed() -> list[Path]:
    """Every committed file: the tracked ones, or under an sdist the files it holds."""
    try:
        listed = subprocess.run(
            ["git", "ls-files", "-z"], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout.split("\0")
        files = [ROOT / name for name in listed if name]
    except (OSError, subprocess.CalledProcessError):
        files = [p for p in ROOT.rglob("*") if not {".venv", "__pycache__"} & {*p.parts}]
    return sorted(p for p in files if p.is_file())


FILES = committed()
DOCUMENTS = [p for p in FILES if p.suffix.lower() in SUFFIXES]
ARCHIVES = [p for p in FILES if p.name.endswith(ARCHIVE)]


def _name(path: Path) -> str:
    return path.relative_to(ROOT).as_posix()


def _check_workbook(data: bytes) -> None:
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        names = archive.namelist()
        assert "docProps/custom.xml" not in names, "custom document properties"
        for name in names:
            part = archive.read(name)
            for marker in MARKERS:
                assert marker not in part, f"{name} contains {marker.decode()}"
            assert not FILLED.search(part), f"{name} names a company or manager"
            for creator in CREATOR.findall(part):
                assert creator in CREATORS, f"{name}: creator {creator!r}"
            for by in REFRESHED.findall(part):
                assert by[1:-1] == b"user", f"{name}: refreshedBy {by.decode()}"
            for a, b in AUTHOR.findall(part):
                author = a or b
                assert author in AUTHORS or THREAD.fullmatch(author), f"{name}: author {author!r}"
            if name.endswith((".xml", ".rels", ".vml")):
                assert not CONTROL.search(part), f"{name}: a control byte"


def _check_text(data: bytes) -> None:
    found = HOME.search(data)
    assert found is None, f"a home folder: {found and found[0]!r}"
    control = CONTROL.search(data)
    assert control is None, f"a control byte: {control and control[0]!r}"


def _check_archive(path: Path) -> None:
    for name, data in archives.members(path).items():
        try:
            (_check_workbook if name.lower().endswith(SUFFIXES) else _check_text)(data)
        except AssertionError as exc:
            raise AssertionError(f"{name}: {exc}") from exc


def test_there_are_documents():
    assert DOCUMENTS
    assert ARCHIVES


@pytest.mark.parametrize("path", DOCUMENTS, ids=_name)
def test_no_personal_data(path):
    _check_workbook(path.read_bytes())


@pytest.mark.parametrize("path", ARCHIVES, ids=_name)
def test_no_personal_data_in_an_archive(path):
    _check_archive(path)


def test_no_home_folder_or_control_byte_in_any_other_file():
    for path in FILES:
        if path.suffix.lower() not in BINARY and path != Path(__file__).resolve():
            try:
                _check_text(path.read_bytes())
            except AssertionError as exc:
                raise AssertionError(f"{_name(path)}: {exc}") from exc


PLANTED = {
    "the account of a cache": ("xl/pivotCache/pivotCacheDefinition1.xml", b' refreshedBy="user"',
                               b' refreshedBy="Jane Doe"', "refreshedBy"),
    "a creator": ("docProps/core.xml", b"</cp:coreProperties>",
                  b"<dc:creator>Jane Doe</dc:creator></cp:coreProperties>", "Jane Doe"),
    "a folder": ("xl/workbook.xml", b"</workbook>", b"<!--/Users/someone/x--></workbook>",
                 "/Users/"),
    "a control byte": ("xl/workbook.xml", b"</workbook>", b"<!--\x01--></workbook>", "control"),
}  # fmt: skip


@pytest.mark.parametrize("planted", PLANTED.values(), ids=PLANTED)
def test_what_an_archive_holds_is_checked(tmp_path, planted, monkeypatch):
    part, old, new, message = planted
    suite = archives.CAPTURES / "xlio/files/pivot_slicers"
    files = archives.members(suite.with_name(suite.name + ARCHIVE))
    name = "all.xlsx"
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(files[name])) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == part:
                assert data.count(old) == 1
                data = data.replace(old, new)
            dst.writestr(info, data)
    files[name] = out.getvalue()
    monkeypatch.setattr(archives, "plain", lambda data: data)  # which would write ``user``
    path = tmp_path / "planted.tar.xz"
    path.write_bytes(archives.packed(files))
    with pytest.raises(AssertionError, match=f"{re.escape(name)}.*{message}"):
        _check_archive(path)


def test_a_home_folder_beside_the_workbooks_is_found(tmp_path):
    path = tmp_path / "planted.tar.xz"
    path.write_bytes(archives.packed({"cases.tsv": b"case\t/Users/someone/x.xlsx\n"}))
    with pytest.raises(AssertionError, match=r"cases\.tsv: a home folder"):
        _check_archive(path)


@pytest.mark.parametrize("path", ARCHIVES, ids=_name)
def test_an_archive_is_packed_as_the_scripts_pack_it(path):
    """The same bytes again, but for what another version of liblzma compresses otherwise."""
    files = archives.members(path)
    assert sum(n.endswith(".xlsx") for n in files) > archives.FEW
    again = archives.packed(files)
    assert lzma.decompress(again) == lzma.decompress(path.read_bytes())
    for name, data in files.items():
        if name.endswith(".xlsx"):
            with zipfile.ZipFile(io.BytesIO(data)) as book:
                assert {i.compress_type for i in book.infolist()} == {zipfile.ZIP_STORED}
