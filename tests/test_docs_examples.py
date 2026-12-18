"""The documentation's examples that run on their own, run in order."""

from __future__ import annotations

import re
from pathlib import Path

import pytest

import xlcraft

DOCS = Path(__file__).parent.parent / "docs"


@pytest.mark.parametrize("page", ["charts"])
def test_a_page_s_examples_run(page: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.chdir(tmp_path)
    blocks = re.findall(r"^```python\n(.*?)^```", (DOCS / f"{page}.md").read_text("utf-8"),
                        re.S | re.M)  # fmt: skip
    assert blocks
    names: dict[str, object] = {}
    for block in blocks:
        exec(compile(block, f"{page}.md", "exec"), names)
    with xlcraft.open("charts.xlsx") as book:
        assert [c.name for c in book.charts if c.sheet == "Data"]
