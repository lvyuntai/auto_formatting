from __future__ import annotations

import re
import shutil
from pathlib import Path

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from .docx_utils import open_document, paragraph_has_page_break, paragraph_has_visual, set_body_paragraph_format, set_heading_paragraph_format, set_page_margins, set_run_fonts
from .heading_rules import classify_heading
from .profiles import load_profile


REFERENCE_TITLE = "\u53c2\u8003\u6587\u732e"
BODY_TITLE = "\u6b63\u6587"
KEYWORDS_TITLE = "\u5173\u952e\u8bcd"
CHINESE_SEMICOLON = "\uff1b"
FIGURE_PREFIX = "\u56fe"
TABLE_PREFIX = "\u8868"
TOC_TITLE = "\u76ee\u5f55"
CHINESE_PERIOD = "\u3002"
CHINESE_COMMA = "\uff0c"
CAPTION_RE = re.compile(r"^[\u56fe\u8868]\s*\d+(?:[-.]\d+)?\s+.{1,60}$")
BODY_START_RE = re.compile(r"^(\u6b63\u6587|\d+(?:\.\d+)*\s+|\u7b2c(?:\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e]+)\u7ae0|\u4e00\u3001)")


def _section_margins(section) -> str:
    return (
        f"top={section.top_margin.cm:.2f}cm, "
        f"bottom={section.bottom_margin.cm:.2f}cm, "
        f"left={section.left_margin.cm:.2f}cm, "
        f"right={section.right_margin.cm:.2f}cm"
    )


def _selected_categories(issue_ids: list[str] | None) -> set[str]:
    if not issue_ids:
        return set()
    return {issue_id.split("-", 1)[0] for issue_id in issue_ids}


def _looks_like_caption(text: str) -> bool:
    if len(text) > 90:
        return False
    return CAPTION_RE.match(text.strip()) is not None


def _looks_like_body_start(text: str) -> bool:
    return BODY_START_RE.match(text.strip()) is not None


def _looks_like_toc_entry(text: str) -> bool:
    stripped = text.strip()
    return "\t" in stripped or bool(re.search(r"[\.\u2026]{2,}\s*\d+\s*$", stripped)) or bool(re.search(r"\s+\d+\s*$", stripped))


def _find_body_paragraph_after_toc(doc):
    seen_toc = False
    for index, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if not seen_toc:
            if text == TOC_TITLE or text.replace(" ", "") == TOC_TITLE:
                seen_toc = True
            continue
        if not text:
            continue
        if _looks_like_body_start(text) and not _looks_like_toc_entry(text):
            return index, paragraph
    return None


def _has_page_break_before(doc, body_index: int) -> bool:
    start = max(0, body_index - 5)
    for paragraph in doc.paragraphs[start : body_index + 1]:
        if paragraph_has_page_break(paragraph):
            return True
    return False


def _ensure_page_break_after_toc(doc) -> dict[str, object] | None:
    found = _find_body_paragraph_after_toc(doc)
    if not found:
        return None
    body_index, body_paragraph = found
    if _has_page_break_before(doc, body_index):
        return None
    break_paragraph = body_paragraph.insert_paragraph_before()
    break_paragraph.add_run().add_break(WD_BREAK.PAGE)
    return {
        "category": "structure",
        "location": f"before paragraph {body_index + 1}",
        "before": "No page break before body",
        "after": "Page break inserted before body",
        "description": "Insert a page break after the table of contents so the body starts on a new page.",
        "automatic": True,
    }


def _find_references_paragraph(doc):
    for index, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if text == REFERENCE_TITLE or text.replace(" ", "") == REFERENCE_TITLE:
            return index, paragraph
    return None


def _ensure_page_break_before_references(doc) -> dict[str, object] | None:
    found = _find_references_paragraph(doc)
    if not found:
        return None
    references_index, references_paragraph = found
    if _has_page_break_before(doc, references_index):
        return None
    break_paragraph = references_paragraph.insert_paragraph_before()
    break_paragraph.add_run().add_break(WD_BREAK.PAGE)
    return {
        "category": "structure",
        "location": f"before paragraph {references_index + 1}",
        "before": "No page break before references",
        "after": "Page break inserted before references",
        "description": "Insert a page break before references so the references section starts on a new page.",
        "automatic": True,
    }


def _replace_paragraph_text(paragraph, text: str) -> None:
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(text)


def _format_headings(doc) -> list[dict[str, object]]:
    changes: list[dict[str, object]] = []
    formatted_count = 0
    spacing_fixes: list[str] = []
    in_body = False
    for paragraph_index, paragraph in enumerate(doc.paragraphs, start=1):
        text = paragraph.text.strip()
        if not text:
            continue
        if text.startswith(REFERENCE_TITLE):
            break
        if not in_body:
            if _looks_like_body_start(text) and not _looks_like_toc_entry(text):
                in_body = True
            else:
                continue
        if _looks_like_toc_entry(text):
            continue
        heading = classify_heading(text)
        if not heading:
            continue
        before = text
        if heading.needs_spacing_fix:
            _replace_paragraph_text(paragraph, heading.normalized_text)
            spacing_fixes.append(f"paragraph {paragraph_index}: {before} -> {heading.normalized_text}")
        set_heading_paragraph_format(paragraph, heading.level)
        formatted_count += 1
    if spacing_fixes:
        changes.append(
            {
                "category": "structure",
                "location": "headings",
                "before": "; ".join(spacing_fixes[:8]),
                "after": "Heading numbers separated from titles by one space",
                "description": f"Normalize spacing for {len(spacing_fixes)} headings.",
                "automatic": True,
            }
        )
    if formatted_count:
        changes.append(
            {
                "category": "structure",
                "location": "headings",
                "before": None,
                "after": "Level 1 Heiti 14pt; level 2 Heiti 12pt; level 3+ Songti 12pt; flush left, no indent",
                "description": f"Normalize {formatted_count} heading paragraphs.",
                "automatic": True,
            }
        )
    return changes


def _remove_paragraph(paragraph) -> None:
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def _set_cell_border(cell, **kwargs) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_borders = tc_pr.first_child_found_in("w:tcBorders")
    if tc_borders is None:
        tc_borders = OxmlElement("w:tcBorders")
        tc_pr.append(tc_borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if edge not in kwargs:
            continue
        tag = "w:{}".format(edge)
        element = tc_borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            tc_borders.append(element)
        for key, value in kwargs[edge].items():
            element.set(qn(f"w:{key}"), str(value))


def _format_tables(doc) -> list[dict[str, object]]:
    changes: list[dict[str, object]] = []
    for table_index, table in enumerate(doc.tables, start=1):
        for row_index, row in enumerate(table.rows):
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.space_before = Pt(0)
                    paragraph.paragraph_format.space_after = Pt(0)
                    paragraph.paragraph_format.line_spacing = 1.0
                    for run in paragraph.runs:
                        set_run_fonts(run)
                        run.font.size = Pt(10.5)
                no_border = {"val": "nil"}
                _set_cell_border(cell, top=no_border, left=no_border, bottom=no_border, right=no_border, insideH=no_border, insideV=no_border)
                if row_index == 0:
                    _set_cell_border(cell, top={"val": "single", "sz": "12", "color": "000000"}, bottom={"val": "single", "sz": "8", "color": "000000"})
                elif row_index == len(table.rows) - 1:
                    _set_cell_border(cell, bottom={"val": "single", "sz": "12", "color": "000000"})
        changes.append(
            {
                "category": "tables",
                "location": f"table {table_index}",
                "before": None,
                "after": "Three-line table borders, Songti/Times New Roman, 10.5pt",
                "description": "Normalize table font and three-line table borders without changing table content.",
                "automatic": True,
            }
        )
    return changes


def apply_basic_fixes(input_path: str | Path, output_path: str | Path, issue_ids: list[str] | None = None) -> dict[str, object]:
    """Apply conservative formatting fixes and return an audit trail."""

    profile = load_profile()
    selected = _selected_categories(issue_ids)
    changes: list[dict[str, object]] = []
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    if not selected:
        shutil.copyfile(input_path, output)
        return {"output_path": str(output), "changes": changes}

    doc = open_document(input_path)
    margin_rules = profile.rules["page"]["margins_without_header_cm"]

    if "page" in selected:
        for index, section in enumerate(doc.sections, start=1):
            before = _section_margins(section)
            set_page_margins(
                section,
                margin_rules["top"],
                margin_rules["bottom"],
                margin_rules["left"],
                margin_rules["right"],
            )
            after = _section_margins(section)
            if before != after:
                changes.append(
                    {
                        "category": "page",
                        "location": f"section {index}",
                        "before": before,
                        "after": after,
                        "description": "Normalize page margins to the default no-header layout.",
                        "automatic": True,
                    }
                )

    if "tables" in selected:
        changes.extend(_format_tables(doc))

    if "structure" in selected:
        toc_change = _ensure_page_break_after_toc(doc)
        if toc_change:
            changes.append(toc_change)
        references_change = _ensure_page_break_before_references(doc)
        if references_change:
            changes.append(references_change)
        changes.extend(_format_headings(doc))

    in_body = False
    body_format_count = 0
    removed_blank_count = 0
    for paragraph_index, paragraph in enumerate(doc.paragraphs, start=1):
        text = paragraph.text.strip()
        if not text and "typography" in selected and in_body:
            if paragraph_has_visual(paragraph):
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                continue
            _remove_paragraph(paragraph)
            removed_blank_count += 1
            continue
        if not text:
            continue
        if text.startswith(REFERENCE_TITLE):
            in_body = False
        if _looks_like_body_start(text):
            in_body = True
        if "keywords" in selected and text.startswith(KEYWORDS_TITLE) and ";" in text:
            before = text
            for run in paragraph.runs:
                run.text = run.text.replace(";", CHINESE_SEMICOLON)
            after = paragraph.text.strip()
            changes.append(
                {
                    "category": "keywords",
                    "location": f"paragraph {paragraph_index}",
                    "before": before,
                    "after": after,
                    "description": "Replace English semicolons with Chinese semicolons in Chinese keywords.",
                    "automatic": True,
                }
            )
        if ("figures" in selected or "tables" in selected) and text.startswith((FIGURE_PREFIX, TABLE_PREFIX)) and _looks_like_caption(text):
            before_text = text
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if paragraph.runs and paragraph.runs[-1].text.endswith((CHINESE_PERIOD, ".", CHINESE_SEMICOLON, ";", CHINESE_COMMA, ",")):
                paragraph.runs[-1].text = paragraph.runs[-1].text.rstrip(CHINESE_PERIOD + ".;" + CHINESE_SEMICOLON + CHINESE_COMMA + ",")
            after_text = paragraph.text.strip()
            if before_text != after_text:
                changes.append(
                    {
                        "category": "captions",
                        "location": f"paragraph {paragraph_index}",
                        "before": before_text,
                        "after": after_text,
                        "description": "Center caption and remove terminal punctuation.",
                        "automatic": True,
                    }
                )
        if "typography" in selected and in_body and len(text) >= 20 and not classify_heading(text) and not _looks_like_caption(text) and not paragraph_has_visual(paragraph):
            set_body_paragraph_format(paragraph)
            body_format_count += 1

    if body_format_count:
        changes.append(
            {
                "category": "typography",
                "location": "body",
                "before": None,
                "after": "Normal style, justified alignment, Chinese Songti/Latin Times New Roman, 12pt, first-line indent 2 chars, 1.5 line spacing, 0pt before/after",
                "description": f"Normalize {body_format_count} body paragraphs.",
                "automatic": True,
            }
        )
    if removed_blank_count:
        changes.append(
            {
                "category": "typography",
                "location": "body",
                "before": f"{removed_blank_count} blank paragraphs",
                "after": "0 blank paragraphs between body paragraphs",
                "description": f"Remove {removed_blank_count} empty paragraphs inside the body.",
                "automatic": True,
            }
        )

    doc.save(str(output))
    return {"output_path": str(output), "changes": changes}
