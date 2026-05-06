from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.document import Document as DocumentObject
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


SECTION_BREAK_TYPES = {
    WD_SECTION.NEW_PAGE: "new_page",
    WD_SECTION.CONTINUOUS: "continuous",
    WD_SECTION.EVEN_PAGE: "even_page",
    WD_SECTION.ODD_PAGE: "odd_page",
}

REFERENCE_PREFIX_RE = re.compile(r"^\s*\[(\d+)\]\s*(.+)")
HEADING_NUM_RE = re.compile(r"^\s*(\d+(?:\.\d+){0,3}|\u7b2c[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e]+[\u7ae0\u8282]|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+[\u3001.])")


def open_document(path: str | Path) -> DocumentObject:
    return Document(str(path))


def paragraph_texts(doc: DocumentObject) -> list[str]:
    return [p.text.strip() for p in doc.paragraphs if p.text.strip()]


def iter_non_empty_paragraphs(doc: DocumentObject) -> Iterable[tuple[int, object, str]]:
    for index, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if text:
            yield index, paragraph, text


def cm(value) -> float | None:
    if value is None:
        return None
    return round(value.cm, 2)


def pt(value) -> float | None:
    if value is None:
        return None
    return round(value.pt, 2)


def is_a4_section(section, tolerance_cm: float = 0.25) -> bool:
    return abs(section.page_width.cm - 21.0) <= tolerance_cm and abs(section.page_height.cm - 29.7) <= tolerance_cm


def approx_equal(actual: float | None, expected: float, tolerance: float = 0.15) -> bool:
    return actual is not None and abs(actual - expected) <= tolerance


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def has_latin(text: str) -> bool:
    return any(("A" <= ch <= "Z") or ("a" <= ch <= "z") for ch in text)


def _rfonts(run):
    r_pr = run._element.rPr
    if r_pr is None:
        return None
    return r_pr.rFonts


def run_font_attr(run, attr: str) -> str | None:
    r_fonts = _rfonts(run)
    if r_fonts is None:
        return None
    return r_fonts.get(qn(f"w:{attr}"))


def latin_font_name(run) -> str | None:
    return run_font_attr(run, "ascii") or run_font_attr(run, "hAnsi") or run.font.name


def east_asia_font_name(run) -> str | None:
    return run_font_attr(run, "eastAsia") or run.font.name


def set_run_fonts(run, east_asia: str = "\u5b8b\u4f53", latin: str = "Times New Roman") -> None:
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    r_fonts.set(qn("w:eastAsia"), east_asia)
    r_fonts.set(qn("w:ascii"), latin)
    r_fonts.set(qn("w:hAnsi"), latin)
    run.font.name = latin


def dominant_font(paragraph) -> str | None:
    fonts: list[str] = []
    for run in paragraph.runs:
        if run.font.name:
            fonts.append(run.font.name)
        for attr in ("eastAsia", "ascii", "hAnsi"):
            value = run_font_attr(run, attr)
            if value:
                fonts.append(value)
    if fonts:
        return max(set(fonts), key=fonts.count)
    if paragraph.style and paragraph.style.font and paragraph.style.font.name:
        return paragraph.style.font.name
    return None


def dominant_size_pt(paragraph) -> float | None:
    sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
    if sizes:
        return round(max(set(sizes), key=sizes.count), 2)
    if paragraph.style and paragraph.style.font and paragraph.style.font.size:
        return round(paragraph.style.font.size.pt, 2)
    return None


def line_spacing(paragraph) -> float | None:
    value = paragraph.paragraph_format.line_spacing
    if isinstance(value, (float, int)):
        return round(float(value), 2)
    return None


def paragraph_spacing_pt(paragraph) -> tuple[float | None, float | None]:
    before = paragraph.paragraph_format.space_before
    after = paragraph.paragraph_format.space_after
    return pt(before), pt(after)


def first_line_indent_chars(paragraph) -> float | None:
    indent = paragraph.paragraph_format.first_line_indent
    if indent is None:
        return None
    return round(indent.pt / 12, 2)


def alignment_name(paragraph) -> str | None:
    if paragraph.alignment is None:
        return None
    return {
        WD_ALIGN_PARAGRAPH.LEFT: "left",
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    }.get(paragraph.alignment, str(paragraph.alignment))


def looks_like_heading(text: str) -> int | None:
    stripped = text.strip()
    if stripped in {"\u6458\u8981", "Abstract", "\u76ee\u5f55", "\u53c2\u8003\u6587\u732e", "\u81f4\u8c22", "\u9644\u5f55"}:
        return 1
    match = HEADING_NUM_RE.match(stripped)
    if not match:
        return None
    token = match.group(1)
    if "." in token:
        return min(token.count(".") + 1, 4)
    return 1


def looks_like_reference(text: str) -> bool:
    return REFERENCE_PREFIX_RE.match(text) is not None


def paragraph_has_visual(paragraph) -> bool:
    element = paragraph._element
    return bool(
        element.xpath(".//w:drawing")
        or element.xpath(".//w:pict")
        or element.xpath(".//w:object")
    )


def paragraph_has_page_break(paragraph) -> bool:
    element = paragraph._element
    return bool(
        element.xpath(".//w:br[@w:type='page']")
        or element.xpath(".//w:lastRenderedPageBreak")
        or element.xpath(".//w:pageBreakBefore")
        or element.xpath(".//w:sectPr")
    )


def set_body_paragraph_format(paragraph) -> None:
    try:
        paragraph.style = "Normal"
    except (KeyError, ValueError):
        pass
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    paragraph.paragraph_format.first_line_indent = Pt(24)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    for run in paragraph.runs:
        set_run_fonts(run)
        run.font.size = Pt(12)


def set_heading_paragraph_format(paragraph, level: int) -> None:
    try:
        paragraph.style = "Normal"
    except (KeyError, ValueError):
        pass
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.left_indent = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.5
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    east_asia = "\u9ed1\u4f53" if level <= 2 else "\u5b8b\u4f53"
    size = Pt(14 if level == 1 else 12)
    for run in paragraph.runs:
        set_run_fonts(run, east_asia=east_asia)
        run.font.size = size
        run.font.bold = False


def set_page_margins(section, top_cm: float, bottom_cm: float, left_cm: float, right_cm: float) -> None:
    section.top_margin = Cm(top_cm)
    section.bottom_margin = Cm(bottom_cm)
    section.left_margin = Cm(left_cm)
    section.right_margin = Cm(right_cm)
