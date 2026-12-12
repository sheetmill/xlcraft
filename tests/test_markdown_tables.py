"""Every row of a Markdown table has its header's cells: GitHub drops the cells past them."""

from __future__ import annotations

import re
import subprocess
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
_SPAN = re.compile(r"(`+).*?\1")  # a code span may hold a | of its own
_SEPARATOR = re.compile(r"^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?$")


def _pages() -> list[str]:
    """The pages git tracks; out of a checkout (an sdist), those of the top folder and docs."""
    try:
        listed = subprocess.run(
            ["git", "ls-files", "*.md"], cwd=ROOT, capture_output=True, text=True, check=True
        ).stdout.split()
    except (OSError, subprocess.CalledProcessError):
        listed = []
    if not listed:
        listed = [
            p.relative_to(ROOT).as_posix() for p in [*ROOT.glob("*.md"), *ROOT.glob("docs/*.md")]
        ]
    return [name for name in listed if (ROOT / name).is_file()]


def _cells(row: str) -> int:
    text = _SPAN.sub("c", row.strip()).replace("\\|", "c")
    return len(text.strip("|").split("|"))


def _misfits(text: str) -> list[str]:
    out: list[str] = []
    lines = text.split("\n")
    wanted = None
    for number, line in enumerate(lines, 1):
        if not line.lstrip().startswith("|"):
            wanted = None
            continue
        following = lines[number] if number < len(lines) else ""
        if wanted is None:
            if _SEPARATOR.match(following.strip()):
                wanted = _cells(line)
            continue
        if _SEPARATOR.match(line.strip()):
            continue
        if _cells(line) != wanted:
            out.append(f"line {number}: {_cells(line)} cells, the header {wanted}")
    return out


@pytest.mark.parametrize("page", _pages())
def test_each_row_has_its_headers_cells(page: str) -> None:
    assert _misfits((ROOT / page).read_text(encoding="utf-8")) == []


def test_a_row_with_a_cell_too_many_is_found() -> None:
    table = "| a | b |\n|---|---|\n| 1 | `x|y` |\n| 1 | 2 | 3 |\n"
    assert _misfits(table) == ["line 4: 3 cells, the header 2"]
