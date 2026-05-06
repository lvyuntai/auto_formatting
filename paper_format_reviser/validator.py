from __future__ import annotations

import re
from pathlib import Path

from docx.document import Document as DocumentObject

from .docx_utils import (
    alignment_name,
    approx_equal,
    cm,
    dominant_font,
    dominant_size_pt,
    east_asia_font_name,
    first_line_indent_chars,
    has_cjk,
    has_latin,
    is_a4_section,
    iter_non_empty_paragraphs,
    latin_font_name,
    line_spacing,
    looks_like_heading,
    looks_like_reference,
    open_document,
    paragraph_has_page_break,
    paragraph_has_visual,
    paragraph_spacing_pt,
)
from .heading_rules import classify_heading, has_mixed_heading_style, is_over_deep_heading
from .models import AnalysisResult, FormatIssue
from .profiles import FormatProfile, load_profile


ZH_ABSTRACT = "\u6458\u8981"
ZH_KEYWORDS = "\u5173\u952e\u8bcd"
TOC = "\u76ee\u5f55"
REFERENCES = "\u53c2\u8003\u6587\u732e"
ACKNOWLEDGEMENTS = "\u81f4\u8c22"
APPENDIX = "\u9644\u5f55"
BODY = "\u6b63\u6587"
CHINESE_SEMICOLON = "\uff1b"
CHINESE_PERIOD = "\u3002"
CHINESE_COMMA = "\uff0c"
BODY_START_RE = re.compile(r"^(\u6b63\u6587|\d+(?:\.\d+)*\s+|\u7b2c(?:\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e]+)\u7ae0|\u4e00\u3001)")


class ThesisFormatValidator:
    def __init__(self, profile: FormatProfile | None = None):
        self.profile = profile or load_profile()
        self._issue_seq = 0

    def analyze_path(self, path: str | Path) -> AnalysisResult:
        doc = open_document(path)
        return self.analyze_document(doc, Path(path).name)

    def analyze_document(self, doc: DocumentObject, document_name: str = "document.docx") -> AnalysisResult:
        self._issue_seq = 0
        result = AnalysisResult(
            profile_id=self.profile.id,
            document_name=document_name,
            paragraph_count=len(doc.paragraphs),
            table_count=len(doc.tables),
            section_count=len(doc.sections),
        )
        result.issues.extend(self._check_sections(doc))
        result.issues.extend(self._check_required_structure(doc))
        result.issues.extend(self._check_toc_page_break(doc))
        result.issues.extend(self._check_references_page_break(doc))
        result.issues.extend(self._check_heading_rules(doc))
        result.issues.extend(self._check_abstract_and_keywords(doc))
        result.issues.extend(self._check_body_typography(doc))
        result.issues.extend(self._check_body_blank_paragraphs(doc))
        result.issues.extend(self._check_references(doc))
        result.issues.extend(self._check_captions(doc))
        result.issues.extend(self._check_tables(doc))
        return result

    def _issue(
        self,
        category,
        severity,
        message: str,
        location: str,
        expected: str,
        actual: str | None = None,
        fixable: bool = False,
    ) -> FormatIssue:
        self._issue_seq += 1
        return FormatIssue(
            id=f"{category}-{self._issue_seq:04d}",
            category=category,
            severity=severity,
            message=message,
            location=location,
            expected=expected,
            actual=actual,
            fixable=fixable,
        )

    def _check_sections(self, doc: DocumentObject) -> list[FormatIssue]:
        issues: list[FormatIssue] = []
        page_rules = self.profile.rules["page"]
        for index, section in enumerate(doc.sections, start=1):
            if not is_a4_section(section):
                issues.append(
                    self._issue(
                        "page",
                        "error",
                        "\u9875\u9762\u5c3a\u5bf8\u4e0d\u662f A4\u3002",
                        f"section {index}",
                        "A4: 21cm x 29.7cm",
                        f"{cm(section.page_width)}cm x {cm(section.page_height)}cm",
                    )
                )
            top = cm(section.top_margin)
            bottom = cm(section.bottom_margin)
            left = cm(section.left_margin)
            right = cm(section.right_margin)
            expected_without_header = page_rules["margins_without_header_cm"]
            expected_with_header = page_rules["margins_with_header_cm"]
            matches_without_header = all(
                [
                    approx_equal(top, expected_without_header["top"]),
                    approx_equal(bottom, expected_without_header["bottom"]),
                    approx_equal(left, expected_without_header["left"]),
                    approx_equal(right, expected_without_header["right"]),
                ]
            )
            matches_with_header = all(
                [
                    approx_equal(top, expected_with_header["top"]),
                    approx_equal(bottom, expected_with_header["bottom"]),
                    approx_equal(left, expected_with_header["left"]),
                    approx_equal(right, expected_with_header["right"]),
                ]
            )
            if not matches_without_header and not matches_with_header:
                issues.append(
                    self._issue(
                        "page",
                        "warning",
                        "\u9875\u8fb9\u8ddd\u4e0e\u9ed8\u8ba4\u89c4\u8303\u4e0d\u5b8c\u5168\u4e00\u81f4\u3002",
                        f"section {index}",
                        "\u65e0\u9875\u7709\u65f6\u4e0a\u4e0b\u5de6\u53f3\u5747\u4e3a 2.5cm\uff1b\u6709\u9875\u7709\u65f6\u4e0a 1.75cm\uff0c\u5176\u4f59 2.5cm",
                        f"top={top}, bottom={bottom}, left={left}, right={right}",
                        fixable=True,
                    )
                )
        return issues

    def _looks_like_body_start(self, text: str) -> bool:
        return BODY_START_RE.match(text.strip()) is not None

    def _looks_like_toc_entry(self, text: str) -> bool:
        stripped = text.strip()
        return "\t" in stripped or bool(re.search(r"[\.\u2026]{2,}\s*\d+\s*$", stripped)) or bool(re.search(r"\s+\d+\s*$", stripped))

    def _find_body_paragraph_after_toc(self, doc: DocumentObject):
        seen_toc = False
        for index, paragraph in enumerate(doc.paragraphs):
            text = paragraph.text.strip()
            if not seen_toc:
                if text == TOC or text.replace(" ", "") == TOC:
                    seen_toc = True
                continue
            if not text:
                continue
            if self._looks_like_body_start(text) and not self._looks_like_toc_entry(text):
                return index, paragraph
        return None

    def _has_page_break_before(self, doc: DocumentObject, body_index: int) -> bool:
        start = max(0, body_index - 5)
        for paragraph in doc.paragraphs[start : body_index + 1]:
            if paragraph_has_page_break(paragraph):
                return True
        return False

    def _check_required_structure(self, doc: DocumentObject) -> list[FormatIssue]:
        text = "\n".join(p.text.strip() for p in doc.paragraphs if p.text.strip())
        issues: list[FormatIssue] = []
        for marker in [ZH_ABSTRACT, ZH_KEYWORDS, "Abstract", "Key Words", TOC, REFERENCES]:
            if marker not in text:
                issues.append(
                    self._issue(
                        "structure",
                        "error",
                        f"\u7f3a\u5c11\u5fc5\u8981\u7ed3\u6784\uff1a{marker}\u3002",
                        "\u5168\u6587",
                        "\u5c01\u9762-\u58f0\u660e-\u4e2d\u6587\u6458\u8981-\u82f1\u6587\u6458\u8981-\u76ee\u5f55-\u6b63\u6587-\u53c2\u8003\u6587\u732e-\u81f4\u8c22-\u9644\u5f55",
                    )
                )
        return issues

    def _check_toc_page_break(self, doc: DocumentObject) -> list[FormatIssue]:
        found = self._find_body_paragraph_after_toc(doc)
        if not found:
            return []
        body_index, _paragraph = found
        if self._has_page_break_before(doc, body_index):
            return []
        return [
            self._issue(
                "structure",
                "warning",
                "\u76ee\u5f55\u540e\u5e94\u63d2\u5165\u5206\u9875\u7b26\uff0c\u6b63\u6587\u9700\u53e6\u9875\u5f00\u59cb\u3002",
                f"before paragraph {body_index + 1}",
                "\u76ee\u5f55\u7ed3\u675f\u540e\u63d2\u5165\u5206\u9875\u7b26",
                "\u672a\u68c0\u6d4b\u5230\u5206\u9875\u7b26",
                fixable=True,
            )
        ]

    def _find_references_paragraph(self, doc: DocumentObject):
        for index, paragraph in enumerate(doc.paragraphs):
            text = paragraph.text.strip()
            if text == REFERENCES or text.replace(" ", "") == REFERENCES:
                return index, paragraph
        return None

    def _check_references_page_break(self, doc: DocumentObject) -> list[FormatIssue]:
        found = self._find_references_paragraph(doc)
        if not found:
            return []
        references_index, _paragraph = found
        if self._has_page_break_before(doc, references_index):
            return []
        return [
            self._issue(
                "structure",
                "warning",
                "\u53c2\u8003\u6587\u732e\u5e94\u53e6\u8d77\u4e00\u9875\u3002",
                f"before paragraph {references_index + 1}",
                "\u53c2\u8003\u6587\u732e\u6807\u9898\u524d\u63d2\u5165\u5206\u9875\u7b26",
                "\u672a\u68c0\u6d4b\u5230\u5206\u9875\u7b26",
                fixable=True,
            )
        ]

    def _check_heading_rules(self, doc: DocumentObject) -> list[FormatIssue]:
        issues: list[FormatIssue] = []
        in_body = False
        for index, _paragraph, text in iter_non_empty_paragraphs(doc):
            if text.startswith(REFERENCES):
                break
            if not in_body:
                if self._looks_like_body_start(text) and not self._looks_like_toc_entry(text):
                    in_body = True
                else:
                    continue
            if self._looks_like_toc_entry(text):
                continue
            heading = classify_heading(text)
            if heading:
                if heading.needs_spacing_fix:
                    issues.append(
                        self._issue(
                            "structure",
                            "warning",
                            "\u6807\u9898\u7f16\u53f7\u548c\u6807\u9898\u6587\u5b57\u4e4b\u95f4\u5e94\u6709\u4e00\u4e2a\u7a7a\u683c\u3002",
                            f"paragraph {index + 1}",
                            heading.normalized_text,
                            text,
                            fixable=True,
                        )
                    )
                continue
            if is_over_deep_heading(text):
                issues.append(
                    self._issue(
                        "structure",
                        "warning",
                        "\u6807\u9898\u5c42\u7ea7\u8fc7\u6df1\uff0c\u9ed8\u8ba4\u89c4\u8303\u4e0d\u5efa\u8bae\u4f7f\u7528\u4e94\u7ea7\u53ca\u4ee5\u4e0b\u6807\u9898\u3002",
                        f"paragraph {index + 1}",
                        "\u6700\u591a\u4f7f\u7528\u5230 1.1.1.1 \u56db\u7ea7\u6807\u9898\uff0c\u76ee\u5f55\u6700\u591a\u5217\u5230\u4e09\u7ea7",
                        text,
                    )
                )
            elif has_mixed_heading_style(text):
                issues.append(
                    self._issue(
                        "structure",
                        "warning",
                        "\u6807\u9898\u4f53\u7cfb\u4e0e\u9ed8\u8ba4\u6570\u5b57\u5206\u7ea7\u89c4\u5219\u6df7\u7528\u3002",
                        f"paragraph {index + 1}",
                        "\u4e00\u7ea7\u6807\u9898\u7528 `\u7b2c1\u7ae0 \u7eea\u8bba`\uff0c\u4e8c\u7ea7\u7528 `1.1 \u7814\u7a76\u80cc\u666f`\uff0c\u4e09\u7ea7\u7528 `1.1.1 \u7814\u7a76\u5185\u5bb9`",
                        text,
                    )
                )
        return issues

    def _check_abstract_and_keywords(self, doc: DocumentObject) -> list[FormatIssue]:
        issues: list[FormatIssue] = []
        texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        joined = "\n".join(texts)
        abstract_match = re.search(r"\u6458\s*\u8981[:\uff1a]?\s*(.+?)(?:\n\s*\u5173\u952e\u8bcd|\u5173\u952e\u8bcd)", joined, re.S)
        if abstract_match:
            abstract = re.sub(r"\s+", "", abstract_match.group(1))
            length = len(abstract)
            limits = self.profile.rules["content_rules"]["abstract_zh_length"]
            if not limits["min"] <= length <= limits["max"]:
                issues.append(
                    self._issue(
                        "abstract",
                        "warning",
                        "\u4e2d\u6587\u6458\u8981\u957f\u5ea6\u4e0d\u5728\u89c4\u8303\u8303\u56f4\u5185\u3002",
                        "\u4e2d\u6587\u6458\u8981",
                        "150-350 \u4e2a\u5b57",
                        f"{length} \u4e2a\u5b57",
                    )
                )

        keyword_line = next((text for text in texts if text.startswith(ZH_KEYWORDS)), None)
        if keyword_line:
            payload = re.split(r"[:\uff1a]", keyword_line, maxsplit=1)
            keywords_text = payload[1] if len(payload) == 2 else keyword_line.replace(ZH_KEYWORDS, "", 1)
            keywords = [item.strip() for item in re.split(r"[\uff1b;]", keywords_text) if item.strip()]
            limits = self.profile.rules["content_rules"]["keywords_count"]
            if not limits["min"] <= len(keywords) <= limits["max"]:
                issues.append(
                    self._issue(
                        "keywords",
                        "warning",
                        "\u4e2d\u6587\u5173\u952e\u8bcd\u6570\u91cf\u4e0d\u7b26\u5408\u89c4\u8303\u3002",
                        "\u4e2d\u6587\u5173\u952e\u8bcd",
                        "3-5 \u4e2a\u5173\u952e\u8bcd",
                        f"{len(keywords)} \u4e2a",
                    )
                )
            if ";" in keywords_text:
                issues.append(
                    self._issue(
                        "keywords",
                        "warning",
                        "\u4e2d\u6587\u5173\u952e\u8bcd\u5e94\u4f7f\u7528\u4e2d\u6587\u5206\u53f7\u5206\u9694\u3002",
                        "\u4e2d\u6587\u5173\u952e\u8bcd",
                        "\u4f7f\u7528 `\uff1b` \u5206\u9694",
                        "\u68c0\u6d4b\u5230\u82f1\u6587\u5206\u53f7 `;`",
                        fixable=True,
                    )
                )
        return issues

    def _check_body_typography(self, doc: DocumentObject) -> list[FormatIssue]:
        issues: list[FormatIssue] = []
        body_rules = self.profile.rules["typography"]["body"]
        in_body = False
        checked_body = 0
        for index, paragraph, text in iter_non_empty_paragraphs(doc):
            if text.startswith(REFERENCES):
                break
            if self._looks_like_body_start(text) or looks_like_heading(text):
                in_body = True
            if not in_body or len(text) < 20 or looks_like_heading(text) or classify_heading(text) or paragraph_has_visual(paragraph):
                continue
            checked_body += 1
            size = dominant_size_pt(paragraph)
            spacing = line_spacing(paragraph)
            before_pt, after_pt = paragraph_spacing_pt(paragraph)
            indent = first_line_indent_chars(paragraph)
            font = dominant_font(paragraph)
            style_name = paragraph.style.name if paragraph.style else None
            if style_name and style_name not in {"Normal", "\u6b63\u6587"}:
                issues.append(self._issue("typography", "warning", "\u6b63\u6587\u6bb5\u843d\u6837\u5f0f\u4e0d\u5e94\u4f7f\u7528\u7f51\u9875\u6216\u975e\u6b63\u6587\u6837\u5f0f\u3002", f"paragraph {index + 1}", "Normal/\u6b63\u6587", style_name, fixable=True))
            if size is not None and abs(size - body_rules["size_pt"]) > 0.75:
                issues.append(self._issue("typography", "warning", "\u6b63\u6587\u5b57\u53f7\u4e0d\u662f\u5c0f\u56db\u53f7\u3002", f"paragraph {index + 1}", "\u5c0f\u56db\u53f7\uff0c\u7ea6 12pt", f"{size}pt", fixable=True))
            if spacing is not None and abs(spacing - body_rules["line_spacing"]) > 0.1:
                issues.append(self._issue("typography", "warning", "\u6b63\u6587\u884c\u8ddd\u4e0d\u662f 1.5 \u500d\u3002", f"paragraph {index + 1}", "1.5 \u500d\u884c\u8ddd", str(spacing), fixable=True))
            if (before_pt is not None and before_pt > 0.5) or (after_pt is not None and after_pt > 0.5):
                issues.append(self._issue("typography", "warning", "\u6b63\u6587\u6bb5\u524d\u6216\u6bb5\u540e\u4e0d\u5e94\u989d\u5916\u7559\u7a7a\u3002", f"paragraph {index + 1}", "\u6bb5\u524d 0pt\uff0c\u6bb5\u540e 0pt", f"\u6bb5\u524d={before_pt or 0}pt, \u6bb5\u540e={after_pt or 0}pt", fixable=True))
            if indent is not None and abs(indent - body_rules["first_line_indent_chars"]) > 0.4:
                issues.append(self._issue("typography", "warning", "\u6b63\u6587\u9996\u884c\u7f29\u8fdb\u4e0d\u662f 2 \u5b57\u7b26\u3002", f"paragraph {index + 1}", "\u9996\u884c\u7f29\u8fdb 2 \u5b57\u7b26", f"{indent} \u5b57\u7b26", fixable=True))
            if has_cjk(text) and font and body_rules["chinese_font"] not in font:
                issues.append(self._issue("typography", "info", "\u6b63\u6587\u4e2d\u6587\u5b57\u4f53\u53ef\u80fd\u4e0d\u7b26\u5408\u89c4\u8303\u3002", f"paragraph {index + 1}", body_rules["chinese_font"], font, fixable=True))
            for run_index, run in enumerate(paragraph.runs, start=1):
                if has_latin(run.text):
                    latin_font = latin_font_name(run)
                    if latin_font and "Times New Roman" not in latin_font:
                        issues.append(self._issue("typography", "warning", "\u6b63\u6587\u82f1\u6587\u5b57\u4f53\u4e0d\u662f Times New Roman\u3002", f"paragraph {index + 1}, run {run_index}", "Times New Roman", latin_font, fixable=True))
                if has_cjk(run.text):
                    east_asia_font = east_asia_font_name(run)
                    if east_asia_font and body_rules["chinese_font"] not in east_asia_font and "Times New Roman" not in east_asia_font:
                        issues.append(self._issue("typography", "info", "\u6b63\u6587\u4e2d\u6587 run \u5b57\u4f53\u53ef\u80fd\u4e0d\u7b26\u5408\u89c4\u8303\u3002", f"paragraph {index + 1}, run {run_index}", body_rules["chinese_font"], east_asia_font, fixable=True))
            if checked_body >= 30:
                break
        return issues

    def _check_body_blank_paragraphs(self, doc: DocumentObject) -> list[FormatIssue]:
        issues: list[FormatIssue] = []
        in_body = False
        blank_locations: list[str] = []
        for index, paragraph in enumerate(doc.paragraphs, start=1):
            text = paragraph.text.strip()
            if text.startswith(REFERENCES):
                break
            if text and (self._looks_like_body_start(text) or looks_like_heading(text)):
                in_body = True
                continue
            if in_body and not text and not paragraph_has_visual(paragraph):
                blank_locations.append(f"paragraph {index}")
                if len(blank_locations) >= 10:
                    break
        if blank_locations:
            issues.append(
                self._issue(
                    "typography",
                    "warning",
                    "\u6b63\u6587\u6bb5\u843d\u4e4b\u95f4\u4e0d\u5e94\u63d2\u5165\u7a7a\u767d\u6bb5\u843d\u3002",
                    ", ".join(blank_locations),
                    "\u666e\u901a\u6b63\u6587\u6bb5\u843d\u95f4\u4e0d\u989d\u5916\u7a7a\u884c\uff0c\u4f7f\u7528\u9996\u884c\u7f29\u8fdb\u548c 1.5 \u500d\u884c\u8ddd",
                    f"\u68c0\u6d4b\u5230 {len(blank_locations)} \u5904\u7a7a\u767d\u6bb5\u843d",
                    fixable=True,
                )
            )
        return issues

    def _check_tables(self, doc: DocumentObject) -> list[FormatIssue]:
        if not doc.tables:
            return []
        return [
            self._issue(
                "tables",
                "info",
                "\u8868\u683c\u5e94\u6309\u4e09\u7ebf\u8868\u548c\u4e94\u53f7\u5b57\u4f53\u683c\u5f0f\u7edf\u4e00\u3002",
                "\u5168\u6587\u8868\u683c",
                "\u8868\u683c\u4e2d\u6587\u5b8b\u4f53\u4e94\u53f7\uff0c\u82f1\u6587 Times New Roman \u4e94\u53f7\uff0c\u7b80\u660e\u4e09\u7ebf\u8868",
                f"\u68c0\u6d4b\u5230 {len(doc.tables)} \u4e2a\u8868\u683c",
                fixable=True,
            )
        ]

    def _check_references(self, doc: DocumentObject) -> list[FormatIssue]:
        issues: list[FormatIssue] = []
        in_refs = False
        previous_number = 0
        allowed_codes = {item["code"] for item in self.profile.references["types"]}
        for index, _paragraph, text in iter_non_empty_paragraphs(doc):
            if text.startswith(REFERENCES):
                in_refs = True
                continue
            if not in_refs:
                continue
            if text.startswith((ACKNOWLEDGEMENTS, APPENDIX)):
                break
            if not looks_like_reference(text):
                continue
            number_match = re.match(r"^\s*\[(\d+)\]", text)
            if number_match:
                number = int(number_match.group(1))
                if previous_number and number != previous_number + 1:
                    issues.append(self._issue("references", "warning", "\u53c2\u8003\u6587\u732e\u5e8f\u53f7\u4e0d\u8fde\u7eed\u3002", f"paragraph {index + 1}", f"[{previous_number + 1}]", f"[{number}]"))
                previous_number = number
            code_match = re.search(r"\[([A-Z]+(?:/[A-Z]+)?)\]", text)
            if not code_match:
                issues.append(self._issue("references", "warning", "\u53c2\u8003\u6587\u732e\u7f3a\u5c11\u6587\u732e\u7c7b\u578b\u6807\u8bc6\u3002", f"paragraph {index + 1}", "\u4f8b\u5982 [J]\u3001[M]\u3001[D]\u3001[C]\u3001[EB/OL]", text[:80]))
            elif code_match.group(1) not in allowed_codes:
                issues.append(self._issue("references", "info", "\u53c2\u8003\u6587\u732e\u7c7b\u578b\u6807\u8bc6\u4e0d\u5728\u9ed8\u8ba4\u793a\u4f8b\u5e93\u4e2d\u3002", f"paragraph {index + 1}", ", ".join(sorted(allowed_codes)), code_match.group(1)))
        return issues

    def _check_captions(self, doc: DocumentObject) -> list[FormatIssue]:
        issues: list[FormatIssue] = []
        for index, paragraph, text in iter_non_empty_paragraphs(doc):
            is_figure_caption = re.match(r"^\u56fe\d+(?:[.-]\d+)?\s+\S+", text)
            is_table_caption = re.match(r"^\u8868\d+(?:[.-]\d+)?\s+\S+", text)
            if not is_figure_caption and not is_table_caption:
                continue
            align = alignment_name(paragraph)
            if align and align != "center":
                issues.append(self._issue("figures" if is_figure_caption else "tables", "warning", "\u56fe\u9898\u6216\u8868\u9898\u5e94\u5c45\u4e2d\u3002", f"paragraph {index + 1}", "\u5c45\u4e2d", align, fixable=True))
            if text.endswith((CHINESE_PERIOD, ".", CHINESE_SEMICOLON, ";", CHINESE_COMMA, ",")):
                issues.append(self._issue("figures" if is_figure_caption else "tables", "warning", "\u56fe\u9898\u6216\u8868\u9898\u672b\u5c3e\u4e0d\u5e94\u52a0\u6807\u70b9\u3002", f"paragraph {index + 1}", "\u6807\u9898\u672b\u5c3e\u65e0\u6807\u70b9", text[-1], fixable=True))
        return issues
