"""The workbook Excel's File > New makes, per platform (private module).

Kept as data in ``blank/``: Excel for Windows' parts as it saves a new workbook untouched (capture
``new_workbook``), with placeholders for what changes from one workbook to the next (the
document's and the views' ids) and for the few values Excel for Mac writes otherwise. The core
properties are made here: the creator and last author from ``author``, the times from the clock.
Excel's ``absPath`` (the folder it saved to) is never written.
"""

from __future__ import annotations

import datetime as dt
import io
import uuid
import zipfile
from importlib import resources

__all__ = ["blank_workbook"]

# What Excel for Mac 16.115 and Excel for Windows (Microsoft 365, build 16.0.20527) write
# differently in a new workbook (capture new_workbook): everything else is the same, byte for
# byte. The window is Excel's on the machine captured.
_PLATFORM = {
    "windows": {
        "APPLICATION": "Microsoft Excel",
        "RUP_BUILD": "30527",
        "CALC_ID": "191029",
        "WINDOW": 'xWindow="-120" yWindow="-120" windowWidth="38640" windowHeight="21120"',
        "FONT_SIZE": "11",
        "SHEET_FORMAT": '<sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/>',
    },
    "mac": {
        "APPLICATION": "Microsoft Macintosh Excel",
        "RUP_BUILD": "11108",
        "CALC_ID": "181029",
        "WINDOW": 'xWindow="11580" yWindow="4880" windowWidth="28040" windowHeight="17180"',
        "FONT_SIZE": "12",
        "SHEET_FORMAT": (
            '<sheetFormatPr baseColWidth="10" defaultRowHeight="16" x14ac:dyDescent="0.2"/>'
        ),
    },
}
_CORE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/'
    'core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org'
    '/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/'
    'XMLSchema-instance">{names}<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
    '<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified></cp:coreProperties>'
)


def _guid() -> str:
    return str(uuid.uuid4()).upper()


def _xml_text(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def blank_workbook(platform: str, author: str, now: dt.datetime | None = None) -> bytes:
    """A new workbook's package, as Excel makes it on ``platform`` (``"windows"``, ``"mac"``)."""
    values = dict(_PLATFORM[platform])
    values |= {"DOCUMENT_ID": _guid(), "VIEW_UID": _guid(), "SHEET_UID": _guid()}
    when = (now or dt.datetime.now(dt.UTC)).strftime("%Y-%m-%dT%H:%M:%SZ")
    name = _xml_text(author)
    names = (
        f"<dc:creator>{name}</dc:creator><cp:lastModifiedBy>{name}</cp:lastModifiedBy>"
        if author
        else ""
    )
    folder = resources.files("xlcraft") / "blank"
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for part in (folder / "PARTS").read_text(encoding="utf-8").split():
            if part == "docProps/core.xml":
                z.writestr(part, _CORE.format(names=names, now=when).encode())
                continue
            data = (folder / part.replace("/", "__")).read_bytes()
            for key, value in values.items():
                data = data.replace(f"@{key}@".encode(), value.encode())
            z.writestr(part, data)
    return out.getvalue()
