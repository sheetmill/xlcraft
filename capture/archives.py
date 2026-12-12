"""A capture suite's workbooks kept as one archive, ``<suite>.tar.xz``.

    uv run python -m capture.archives list              # each archive, its workbooks and sizes
    uv run python -m capture.archives pack FOLDER...    # FOLDER.tar.xz in each folder's place

``tar xf <suite>.tar.xz`` gives the workbooks, which open as any others: their parts are stored
uncompressed, so that the archive compresses what they share (the figures: CAPTURING.md,
"Archives of workbooks"). The files a suite keeps beside its workbooks (``.ref``, ``cases.tsv``)
go along.

An archive is the same bytes from the same files under one version of liblzma: its members sorted,
without owners, every date fixed. ``refreshedBy`` in a pivot cache, the account Excel ran under,
becomes ``user`` as a workbook is packed. A folder of one or two workbooks stays a folder.
Scripts and tests read a suite through :func:`folder`, packed or not.
"""

from __future__ import annotations

import argparse
import functools
import io
import lzma
import re
import shutil
import tarfile
import tempfile
import zipfile
from collections.abc import Iterable
from pathlib import Path

CAPTURES = Path(__file__).resolve().parents[1] / "tests" / "captures"
SUFFIX = ".tar.xz"
FEW = 2
"""As many workbooks as a suite keeps in a folder."""
_DATE = (1980, 1, 1, 0, 0, 0)
_REFRESHED_BY = re.compile(rb"""(\brefreshedBy\s*=\s*)(?:"[^"]*"|'[^']*')""")
_UNPACKED: list[tempfile.TemporaryDirectory[str]] = []  # each removed as the process ends


def plain(data: bytes) -> bytes:
    """A workbook with its parts as they are, in their order, stored uncompressed, undated, and its
    pivot caches refreshed by ``user``."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for held in src.infolist():
            body = src.read(held)
            if held.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                body = _REFRESHED_BY.sub(rb'\1"user"', body)
            info = zipfile.ZipInfo(held.filename, _DATE)
            info.create_system = 0  # as Excel's, on every platform
            dst.writestr(info, body)
    return out.getvalue()


def packed(files: dict[str, bytes]) -> bytes:
    """The archive of ``files``, by name."""
    out = io.BytesIO()
    with tarfile.open(fileobj=out, mode="w", format=tarfile.USTAR_FORMAT) as tar:
        for name in sorted(files):
            data = plain(files[name]) if name.endswith(".xlsx") else files[name]
            info = tarfile.TarInfo(name)  # no owner, dated 1970, readable by all
            info.size = len(data)
            tar.addfile(info, io.BytesIO(data))
    return lzma.compress(out.getvalue(), preset=9)


def members(archive: Path) -> dict[str, bytes]:
    """An archive's files, by name."""
    out = {}
    with tarfile.open(archive) as tar:
        for info in tar:
            held = tar.extractfile(info)
            if held is None or Path(info.name).name != info.name:
                raise ValueError(f"{archive.name}: {info.name!r} is not a file of its own")
            out[info.name] = held.read()
    return out


def pack(suite: Path) -> Path:
    """Put the archive of the folder ``suite`` in its place."""
    archive = suite.with_name(suite.name + SUFFIX)
    archive.write_bytes(packed({p.name: p.read_bytes() for p in suite.iterdir()}))
    shutil.rmtree(suite)
    return archive


def settled(made: Iterable[Path]) -> list[Path]:
    """The files ``made``, each folder of more than :data:`FEW` workbooks among them packed."""
    files = list(made)
    suites = {p.parent for p in files if p.suffix == ".xlsx"}
    many = {s for s in suites if len(list(s.glob("*.xlsx"))) > FEW}
    archives = [pack(s) for s in sorted(many)]
    return [*(p for p in files if p.parent not in many), *archives]


@functools.cache
def folder(suite: Path) -> Path:
    """The folder of a suite's files: ``suite`` itself, or its archive unpacked for this process."""
    if suite.is_dir():
        return suite
    files = members(suite.with_name(suite.name + SUFFIX))
    _UNPACKED.append(tempfile.TemporaryDirectory(prefix="xlcraft-captures-"))
    out = Path(_UNPACKED[-1].name) / suite.name
    out.mkdir()
    for name, data in files.items():
        (out / name).write_bytes(data)
    return out


def workbook(path: Path) -> Path:
    """A suite's workbook by the place it would have in the suite's folder."""
    return folder(path.parent) / path.name


def all_archives() -> list[Path]:
    """Every archive of the captures."""
    return sorted(CAPTURES.rglob(f"*{SUFFIX}"))


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["list", "pack"])
    parser.add_argument("folders", nargs="*", type=Path)
    args = parser.parse_args()
    if args.action == "pack":
        for suite in args.folders:
            print(pack(suite))
        return
    for archive in all_archives():
        books = [d for n, d in members(archive).items() if n.endswith(".xlsx")]
        print(
            f"{archive.relative_to(CAPTURES)}: {len(books)} workbooks, "
            f"{sum(map(len, books)):,} bytes in {archive.stat().st_size:,}"
        )


if __name__ == "__main__":
    main()
