"""Batch stage 3: build the Arabic .docx from OCR text.

Replaces the manual "paste _full_body.txt into Word" step. Each OCR line
becomes its own right-to-left paragraph in Traditional Arabic (as pasting into
Word does), and every source page is introduced by one marker paragraph in the
pipeline's single marker style, a literal ``[[page N]]``. Translate copies
those markers through untouched and Format mode splits on and strips them.

If a matching footnotes file exists (arabic-ocr's ``_full_notes.txt``), each
page's notes follow that page's body, at the page end as in the printed book.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from .builder import _set_arabic_run, _set_rtl_paragraph

PAGE_MARKER = "[[page {n}]]"
_MARKER_RE = re.compile(r"^\s*\[\[\s*page\s+(\d+)\s*\]\]\s*$", re.IGNORECASE)
BODY_SIZE_PT = 14
NOTES_SIZE_PT = 12


def split_pages(text: str) -> list[tuple[Optional[int], list[str]]]:
    """Split OCR text on ``[[page N]]`` lines into (page, lines). Text with no
    markers is one unnumbered page (page None)."""
    pages: list[tuple[Optional[int], list[str]]] = []
    current: Optional[int] = None
    lines: list[str] = []
    seen_marker = False
    for raw in text.splitlines():
        m = _MARKER_RE.match(raw)
        if m:
            if seen_marker or any(line.strip() for line in lines):
                pages.append((current, lines))
            current, lines, seen_marker = int(m.group(1)), [], True
        else:
            lines.append(raw)
    if seen_marker or any(line.strip() for line in lines):
        pages.append((current, lines))
    return pages


def count_pages(text: str) -> int:
    return max(1, len(split_pages(text)))


def _set_document_rtl(document) -> None:
    sect_pr = document.sections[0]._sectPr
    if sect_pr.find(qn("w:bidi")) is None:
        sect_pr.append(OxmlElement("w:bidi"))


def _add_marker(document, page: int) -> None:
    paragraph = document.add_paragraph()
    run = paragraph.add_run(PAGE_MARKER.format(n=page))
    run.font.size = Pt(10)


def _add_arabic_line(document, text: str, size_pt: int) -> None:
    paragraph = document.add_paragraph()
    _set_rtl_paragraph(paragraph)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _set_arabic_run(paragraph.add_run(text), size_pt)


def build_arabic_docx(
    body_text: str,
    out_path: Path,
    notes_text: Optional[str] = None,
) -> int:
    """Write the Arabic .docx; return the number of pages."""
    notes_by_page: dict[Optional[int], list[str]] = {}
    if notes_text:
        for page, lines in split_pages(notes_text):
            notes_by_page[page] = lines

    document = Document()
    _set_document_rtl(document)
    pages = split_pages(body_text)
    for page, lines in pages:
        if page is not None:
            _add_marker(document, page)
        for line in lines:
            if line.strip():
                _add_arabic_line(document, line.strip(), BODY_SIZE_PT)
        for line in notes_by_page.get(page, []):
            if line.strip():
                _add_arabic_line(document, line.strip(), NOTES_SIZE_PT)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    document.save(str(out_path))
    return max(1, len(pages))
