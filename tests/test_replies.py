"""Replies to threaded comments, as Excel writes them (xlio's capture ``reply_add``, Windows)."""

from __future__ import annotations

import re
import zipfile

import pytest

import xlcraft


def _parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode() for n in z.namelist() if n.endswith(".xml")}


def test_a_reply_joins_the_thread_with_its_author_and_note_line(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.new(author="Writer") as book:
        sheet = book["Sheet1"]
        sheet.set("B2", 1)
        sheet.add_comment("B2", "Check this")
        sheet.add_reply("B2", "Checked", author="Reviewer")
        sheet.add_reply("B2", "Thanks")
        book.save(out, recalculate="off")
    parts = _parts(out)
    threads = next(v for k, v in parts.items() if "threadedComments/" in k)
    comments = re.findall(r"<threadedComment\b[^>]*>", threads)
    assert len(comments) == 3
    first = re.search(r'\bid="([^"]+)"', comments[0])[1]  # type: ignore[index]
    assert all(f'parentId="{first}"' in c for c in comments[1:])
    texts = re.findall(r"<text>(.*?)</text>", threads)
    assert texts == ["Check this", "Checked", "Thanks"]
    persons = next(v for k, v in parts.items() if "persons/" in k)
    assert sorted(re.findall(r'displayName="([^"]+)"', persons)) == ["Reviewer", "Writer"]
    note = next(v for k, v in parts.items() if re.search(r"xl/comments\d*\.xml$", k))
    assert note.count("Reply:") == 2


def test_a_reply_needs_a_thread_and_an_author():
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        with pytest.raises(ValueError, match="no threaded comment"):
            sheet.add_reply("B2", "x", author="A")
        sheet.add_comment("B2", "y", author="A")
        with pytest.raises(ValueError, match="author"):
            sheet.add_reply("B2", "z")
