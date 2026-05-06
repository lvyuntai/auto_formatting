from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from paper_format_reviser.profiles import load_profile
from paper_format_reviser.validator import ThesisFormatValidator


class ProfileAndValidatorTests(unittest.TestCase):
    def test_default_profile_loads_template(self) -> None:
        profile = load_profile()
        self.assertEqual(profile.id, "niu-undergrad-thesis")
        self.assertTrue(profile.template_path.exists())
        self.assertEqual(profile.rules["page"]["paper"], "A4")
        self.assertEqual(profile.references["standard"], "GB/T 7714-2015")

    def test_validator_detects_common_format_issues(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            doc = Document()
            section = doc.sections[0]
            section.page_width = Cm(20)
            section.page_height = Cm(28)
            section.top_margin = Cm(1)
            section.bottom_margin = Cm(1)
            section.left_margin = Cm(1)
            section.right_margin = Cm(1)
            doc.add_paragraph("\u6458\u8981\uff1a\u592a\u77ed")
            doc.add_paragraph("\u5173\u952e\u8bcd\uff1a\u683c\u5f0f;\u68c0\u6d4b")
            doc.add_paragraph("Abstract: short")
            doc.add_paragraph("Key Words: format; check")
            doc.add_paragraph("\u76ee\u5f55")
            body = doc.add_paragraph("\u6b63\u6587")
            body.add_run("\u8fd9\u662f\u6b63\u6587\u90e8\u5206\uff0c\u7528\u4e8e\u6d4b\u8bd5\u5b57\u53f7\u3001\u7f29\u8fdb\u548c\u884c\u8ddd\u662f\u5426\u80fd\u88ab\u68c0\u6d4b\u51fa\u6765\u3002")
            paragraph = doc.add_paragraph("\u8fd9\u662f\u4e00\u6bb5\u957f\u5ea6\u8db3\u591f\u7684\u6b63\u6587\u5185\u5bb9\uff0c\u4f46\u662f\u5b83\u6ca1\u6709\u8bbe\u7f6e\u89c4\u8303\u8981\u6c42\u7684\u9996\u884c\u7f29\u8fdb\u548c\u4e00\u70b9\u4e94\u500d\u884c\u8ddd\u3002")
            paragraph.runs[0].font.size = Pt(10)
            doc.add_paragraph("\u53c2\u8003\u6587\u732e")
            doc.add_paragraph("[1] \u4f5c\u8005. \u6ca1\u6709\u7c7b\u578b\u6807\u8bc6\u7684\u53c2\u8003\u6587\u732e. \u51fa\u7248\u793e, 2024.")
            path = tmp_path / "bad.docx"
            doc.save(path)

            result = ThesisFormatValidator().analyze_path(path)
            categories = {issue.category for issue in result.issues}
            self.assertIn("page", categories)
            self.assertIn("keywords", categories)
            self.assertIn("references", categories)
            self.assertGreaterEqual(result.to_dict()["issue_count"], 4)

    def test_validator_detects_latin_font_and_paragraph_spacing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "latin-spacing.docx"
            doc = Document()
            doc.add_paragraph("Abstract: short")
            doc.add_paragraph("Key Words: format; check")
            doc.add_paragraph("\u6458\u8981\uff1a\u8fd9\u662f\u4e00\u6bb5\u957f\u5ea6\u5c1a\u53ef\u7684\u6458\u8981\u5360\u4f4d\u6587\u5b57\uff0c\u7528\u4e8e\u8ba9\u6587\u6863\u7ed3\u6784\u88ab\u68c0\u6d4b\u3002")
            doc.add_paragraph("\u5173\u952e\u8bcd\uff1a\u683c\u5f0f\uff1b\u68c0\u6d4b\uff1b\u8bba\u6587")
            doc.add_paragraph("\u76ee\u5f55")
            doc.add_paragraph("\u6b63\u6587")
            if "Normal (Web)" not in [style.name for style in doc.styles]:
                doc.styles.add_style("Normal (Web)", WD_STYLE_TYPE.PARAGRAPH)
            paragraph = doc.add_paragraph()
            paragraph.style = "Normal (Web)"
            paragraph.paragraph_format.space_after = Pt(12)
            paragraph.paragraph_format.line_spacing = 1.5
            paragraph.paragraph_format.first_line_indent = Pt(24)
            paragraph.add_run("\u8fd9\u662f\u5305\u542b ")
            run = paragraph.add_run("Conditional DiT")
            run.font.name = "Arial"
            r_fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
            r_fonts.set(qn("w:ascii"), "Arial")
            r_fonts.set(qn("w:hAnsi"), "Arial")
            paragraph.add_run(" \u7684\u6b63\u6587\u6bb5\u843d\uff0c\u9700\u8981\u68c0\u6d4b\u82f1\u6587\u5b57\u4f53\u548c\u6bb5\u540e\u95f4\u8ddd\u3002")
            doc.add_paragraph("\u53c2\u8003\u6587\u732e")
            doc.save(path)

            result = ThesisFormatValidator().analyze_path(path)
            messages = [issue.message for issue in result.issues]
            self.assertIn("\u6b63\u6587\u82f1\u6587\u5b57\u4f53\u4e0d\u662f Times New Roman\u3002", messages)
            self.assertIn("\u6b63\u6587\u6bb5\u524d\u6216\u6bb5\u540e\u4e0d\u5e94\u989d\u5916\u7559\u7a7a\u3002", messages)
            self.assertIn("\u6b63\u6587\u6bb5\u843d\u6837\u5f0f\u4e0d\u5e94\u4f7f\u7528\u7f51\u9875\u6216\u975e\u6b63\u6587\u6837\u5f0f\u3002", messages)

    def test_validator_detects_blank_body_paragraphs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "blank-body.docx"
            doc = Document()
            doc.add_paragraph("Abstract: short")
            doc.add_paragraph("Key Words: format; check")
            doc.add_paragraph("\u6458\u8981\uff1a\u8fd9\u662f\u4e00\u6bb5\u6458\u8981\u5360\u4f4d\u6587\u5b57\uff0c\u7528\u6765\u8ba9\u6587\u6863\u7ed3\u6784\u5b8c\u6574\u3002")
            doc.add_paragraph("\u5173\u952e\u8bcd\uff1a\u683c\u5f0f\uff1b\u68c0\u6d4b\uff1b\u8bba\u6587")
            doc.add_paragraph("\u76ee\u5f55")
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba")
            doc.add_paragraph("\u8fd9\u662f\u7b2c\u4e00\u6bb5\u6b63\u6587\uff0c\u6bb5\u540e\u4e0d\u5e94\u8be5\u901a\u8fc7\u7a7a\u767d\u6bb5\u843d\u6765\u62c9\u5f00\u8ddd\u79bb\u3002")
            doc.add_paragraph("")
            doc.add_paragraph("\u8fd9\u662f\u7b2c\u4e8c\u6bb5\u6b63\u6587\uff0c\u5e94\u8be5\u7d27\u63a5\u4e0a\u4e00\u6bb5\u5e76\u4f9d\u9760\u9996\u884c\u7f29\u8fdb\u533a\u5206\u6bb5\u843d\u3002")
            doc.add_paragraph("\u53c2\u8003\u6587\u732e")
            doc.save(path)

            result = ThesisFormatValidator().analyze_path(path)
            self.assertIn("\u6b63\u6587\u6bb5\u843d\u4e4b\u95f4\u4e0d\u5e94\u63d2\u5165\u7a7a\u767d\u6bb5\u843d\u3002", [issue.message for issue in result.issues])

    def test_validator_detects_missing_page_break_after_toc(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "toc-no-break.docx"
            doc = Document()
            doc.add_paragraph("Abstract: short")
            doc.add_paragraph("Key Words: format; check")
            doc.add_paragraph("\u6458\u8981\uff1a\u8fd9\u662f\u4e00\u6bb5\u6458\u8981\u5360\u4f4d\u6587\u5b57\uff0c\u7528\u6765\u8ba9\u6587\u6863\u7ed3\u6784\u5b8c\u6574\u3002")
            doc.add_paragraph("\u5173\u952e\u8bcd\uff1a\u683c\u5f0f\uff1b\u68c0\u6d4b\uff1b\u8bba\u6587")
            doc.add_paragraph("\u76ee\u5f55")
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba 1")
            doc.add_paragraph("1.1 \u7814\u7a76\u80cc\u666f 2")
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba")
            doc.add_paragraph("\u8fd9\u662f\u6b63\u6587\u5185\u5bb9\u3002")
            doc.add_paragraph("\u53c2\u8003\u6587\u732e")
            doc.save(path)

            result = ThesisFormatValidator().analyze_path(path)
            self.assertIn("\u76ee\u5f55\u540e\u5e94\u63d2\u5165\u5206\u9875\u7b26\uff0c\u6b63\u6587\u9700\u53e6\u9875\u5f00\u59cb\u3002", [issue.message for issue in result.issues])

    def test_validator_detects_missing_page_break_before_references(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "references-no-break.docx"
            doc = Document()
            doc.add_paragraph("\u76ee\u5f55")
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba")
            doc.add_paragraph("\u8fd9\u662f\u6b63\u6587\u5185\u5bb9\u3002")
            doc.add_paragraph("\u53c2\u8003\u6587\u732e")
            doc.add_paragraph("[1] Author. Title[J]. Journal, 2024.")
            doc.save(path)

            result = ThesisFormatValidator().analyze_path(path)
            self.assertIn("\u53c2\u8003\u6587\u732e\u5e94\u53e6\u8d77\u4e00\u9875\u3002", [issue.message for issue in result.issues])

    def test_validator_detects_heading_spacing_and_mixed_numbering(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "headings.docx"
            doc = Document()
            doc.add_paragraph("\u76ee\u5f55")
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba 1")
            doc.add_paragraph("1.1 \u7814\u7a76\u80cc\u666f 2")
            doc.add_paragraph("\u7b2c1\u7ae0\u7eea\u8bba")
            doc.add_paragraph("1.1\u7814\u7a76\u80cc\u666f")
            doc.add_paragraph("\u4e00\u3001\u7814\u7a76\u76ee\u7684")
            doc.add_paragraph("1.1.1.1.1 \u8fc7\u6df1\u6807\u9898")
            doc.add_paragraph("\u53c2\u8003\u6587\u732e")
            doc.save(path)

            result = ThesisFormatValidator().analyze_path(path)
            messages = [issue.message for issue in result.issues]
            spacing_message = "\u6807\u9898\u7f16\u53f7\u548c\u6807\u9898\u6587\u5b57\u4e4b\u95f4\u5e94\u6709\u4e00\u4e2a\u7a7a\u683c\u3002"
            self.assertGreaterEqual(messages.count(spacing_message), 2)
            self.assertIn("\u6807\u9898\u4f53\u7cfb\u4e0e\u9ed8\u8ba4\u6570\u5b57\u5206\u7ea7\u89c4\u5219\u6df7\u7528\u3002", messages)
            self.assertIn("\u6807\u9898\u5c42\u7ea7\u8fc7\u6df1\uff0c\u9ed8\u8ba4\u89c4\u8303\u4e0d\u5efa\u8bae\u4f7f\u7528\u4e94\u7ea7\u53ca\u4ee5\u4e0b\u6807\u9898\u3002", messages)
            spacing_issues = [issue for issue in result.issues if issue.message == spacing_message]
            self.assertTrue(all(issue.fixable for issue in spacing_issues))


if __name__ == "__main__":
    unittest.main()
