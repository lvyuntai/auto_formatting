from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from paper_format_reviser.fixer import apply_basic_fixes
from paper_format_reviser.docx_utils import latin_font_name


class FixerTests(unittest.TestCase):
    def _make_doc(self, path: Path) -> None:
        doc = Document()
        doc.add_paragraph("\u6b63\u6587")
        doc.add_paragraph("\u56fe4-1\u7ed9\u51fa\u4e86\u672c\u6587\u65b9\u6cd5\u7684\u603b\u4f53\u6846\u67b6\u3002\u8fd9\u662f\u666e\u901a\u6b63\u6587\uff0c\u4e0d\u662f\u9898\u6ce8\u3002")
        doc.add_paragraph("\u56fe4-1 \u603b\u4f53\u6846\u67b6\u3002")
        doc.save(path)

    def test_empty_issue_ids_copy_without_changes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            self._make_doc(source)
            result = apply_basic_fixes(source, target, [])
            self.assertEqual(result["changes"], [])
            source_doc = Document(str(source))
            target_doc = Document(str(target))
            self.assertEqual([p.text for p in source_doc.paragraphs], [p.text for p in target_doc.paragraphs])

    def test_caption_fix_does_not_modify_body_figure_sentence(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            self._make_doc(source)
            result = apply_basic_fixes(source, target, ["figures-0001"])
            revised = Document(str(target))
            self.assertEqual(revised.paragraphs[1].text, "\u56fe4-1\u7ed9\u51fa\u4e86\u672c\u6587\u65b9\u6cd5\u7684\u603b\u4f53\u6846\u67b6\u3002\u8fd9\u662f\u666e\u901a\u6b63\u6587\uff0c\u4e0d\u662f\u9898\u6ce8\u3002")
            self.assertEqual(revised.paragraphs[2].text, "\u56fe4-1 \u603b\u4f53\u6846\u67b6")
            self.assertEqual(revised.paragraphs[2].alignment, WD_ALIGN_PARAGRAPH.CENTER)
            self.assertEqual(len(result["changes"]), 1)

    def test_typography_fix_sets_latin_font_and_zero_paragraph_spacing(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            doc = Document()
            doc.add_paragraph("\u6b63\u6587")
            paragraph = doc.add_paragraph()
            paragraph.paragraph_format.space_before = Pt(6)
            paragraph.paragraph_format.space_after = Pt(12)
            paragraph.add_run("\u8fd9\u662f\u4e00\u6bb5\u5305\u542b ")
            run = paragraph.add_run("RadarTokenizer")
            run.font.name = "Arial"
            r_fonts = run._element.get_or_add_rPr().get_or_add_rFonts()
            r_fonts.set(qn("w:ascii"), "Arial")
            r_fonts.set(qn("w:hAnsi"), "Arial")
            paragraph.add_run(" \u7684\u6b63\u6587\u6bb5\u843d\uff0c\u7528\u6765\u9a8c\u8bc1\u82f1\u6587\u5b57\u4f53\u4fee\u8ba2\u548c\u6bb5\u95f4\u8ddd\u3002")
            doc.save(source)

            result = apply_basic_fixes(source, target, ["typography-0001"])
            revised = Document(str(target))
            fixed_paragraph = revised.paragraphs[1]
            self.assertEqual(fixed_paragraph.paragraph_format.space_before.pt, 0)
            self.assertEqual(fixed_paragraph.paragraph_format.space_after.pt, 0)
            self.assertEqual(latin_font_name(fixed_paragraph.runs[1]), "Times New Roman")
            self.assertEqual(fixed_paragraph.runs[1].font.size.pt, 12)
            self.assertTrue(any(change["category"] == "typography" for change in result["changes"]))

    def test_typography_fix_removes_blank_body_paragraphs_and_web_style(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            doc = Document()
            if "Normal (Web)" not in [style.name for style in doc.styles]:
                doc.styles.add_style("Normal (Web)", WD_STYLE_TYPE.PARAGRAPH)
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba")
            paragraph = doc.add_paragraph("\u8fd9\u662f\u7b2c\u4e00\u7ae0\u7684\u6b63\u6587\u6bb5\u843d\uff0c\u539f\u672c\u5e26\u6709\u7f51\u9875\u6837\u5f0f\uff0c\u4fee\u8ba2\u540e\u5e94\u8be5\u5207\u56de Normal \u6837\u5f0f\u3002")
            paragraph.style = "Normal (Web)"
            doc.add_paragraph("")
            doc.add_paragraph("\u8fd9\u662f\u7b2c\u4e00\u7ae0\u7684\u7b2c\u4e8c\u6bb5\u6b63\u6587\uff0c\u4e0e\u4e0a\u4e00\u6bb5\u4e4b\u95f4\u4e0d\u5e94\u8be5\u4fdd\u7559\u771f\u5b9e\u7a7a\u767d\u6bb5\u843d\u3002")
            doc.save(source)

            result = apply_basic_fixes(source, target, ["typography-0001"])
            revised = Document(str(target))
            texts = [paragraph.text for paragraph in revised.paragraphs]
            self.assertNotIn("", texts)
            self.assertEqual(revised.paragraphs[1].style.name, "Normal")
            self.assertEqual(revised.paragraphs[1].paragraph_format.space_after.pt, 0)
            self.assertTrue(any("Remove 1 empty paragraphs" in change["description"] for change in result["changes"]))

    def test_typography_fix_preserves_visual_only_paragraphs(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            doc = Document()
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba")
            paragraph = doc.add_paragraph()
            run = paragraph.add_run()
            drawing = OxmlElement("w:drawing")
            run._element.append(drawing)
            drawing.append(OxmlElement("wp:inline"))
            doc.add_paragraph("")
            doc.add_paragraph("\u8fd9\u662f\u56fe\u7247\u540e\u9762\u7684\u6b63\u6587\u6bb5\u843d\uff0c\u5e94\u8be5\u4fee\u8ba2\u683c\u5f0f\uff0c\u4f46\u4e0d\u5e94\u5220\u9664\u4e0a\u65b9\u7684\u56fe\u7247\u6bb5\u843d\u3002")
            doc.save(source)

            apply_basic_fixes(source, target, ["typography-0001"])
            revised = Document(str(target))
            visual_count = sum(1 for paragraph in revised.paragraphs if paragraph._element.xpath(".//w:drawing"))
            self.assertEqual(visual_count, 1)

    def test_table_fix_preserves_table_content(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            doc = Document()
            table = doc.add_table(rows=2, cols=2)
            table.cell(0, 0).text = "Step"
            table.cell(0, 1).text = "MAE"
            table.cell(1, 0).text = "t+1"
            table.cell(1, 1).text = "0.0511"
            doc.save(source)

            result = apply_basic_fixes(source, target, ["tables-0001"])
            revised = Document(str(target))
            self.assertEqual(len(revised.tables), 1)
            self.assertEqual(revised.tables[0].cell(1, 1).text, "0.0511")
            self.assertTrue(any(change["category"] == "tables" for change in result["changes"]))

    def test_structure_fix_inserts_page_break_after_toc(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            doc = Document()
            doc.add_paragraph("\u76ee\u5f55")
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba 1")
            doc.add_paragraph("1.1 \u7814\u7a76\u80cc\u666f 2")
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba")
            doc.add_paragraph("\u8fd9\u662f\u6b63\u6587\u5185\u5bb9\u3002")
            doc.save(source)

            result = apply_basic_fixes(source, target, ["structure-0001"])
            revised = Document(str(target))
            body_index = next(i for i, paragraph in enumerate(revised.paragraphs) if paragraph.text.strip() == "\u7b2c1\u7ae0 \u7eea\u8bba")
            self.assertTrue(revised.paragraphs[body_index - 1]._element.xpath(".//w:br[@w:type='page']"))
            self.assertTrue(any(change["category"] == "structure" for change in result["changes"]))

    def test_structure_fix_inserts_page_break_before_references(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            doc = Document()
            doc.add_paragraph("\u7b2c1\u7ae0 \u7eea\u8bba")
            doc.add_paragraph("\u8fd9\u662f\u6b63\u6587\u5185\u5bb9\u3002")
            doc.add_paragraph("\u53c2\u8003\u6587\u732e")
            doc.add_paragraph("[1] Author. Title[J]. Journal, 2024.")
            doc.save(source)

            result = apply_basic_fixes(source, target, ["structure-0001"])
            revised = Document(str(target))
            refs_index = next(i for i, paragraph in enumerate(revised.paragraphs) if paragraph.text.strip() == "\u53c2\u8003\u6587\u732e")
            self.assertTrue(revised.paragraphs[refs_index - 1]._element.xpath(".//w:br[@w:type='page']"))
            self.assertTrue(any("before references" in change["description"] for change in result["changes"]))

    def test_structure_fix_normalizes_heading_spacing_and_format(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "source.docx"
            target = Path(tmp) / "target.docx"
            doc = Document()
            doc.add_paragraph("\u7b2c1\u7ae0\u7eea\u8bba")
            doc.add_paragraph("1.1\u7814\u7a76\u80cc\u666f")
            doc.add_paragraph("1.1.1\u7814\u7a76\u5185\u5bb9")
            doc.add_paragraph("\u4e00\u3001\u4e0d\u81ea\u52a8\u6539\u7f16\u53f7")
            doc.save(source)

            result = apply_basic_fixes(source, target, ["structure-0001"])
            revised = Document(str(target))
            self.assertEqual(revised.paragraphs[0].text, "\u7b2c1\u7ae0 \u7eea\u8bba")
            self.assertEqual(revised.paragraphs[1].text, "1.1 \u7814\u7a76\u80cc\u666f")
            self.assertEqual(revised.paragraphs[2].text, "1.1.1 \u7814\u7a76\u5185\u5bb9")
            self.assertEqual(revised.paragraphs[3].text, "\u4e00\u3001\u4e0d\u81ea\u52a8\u6539\u7f16\u53f7")
            self.assertEqual(revised.paragraphs[0].paragraph_format.first_line_indent.pt, 0)
            self.assertEqual(revised.paragraphs[0].runs[0].font.size.pt, 14)
            self.assertEqual(revised.paragraphs[1].runs[0].font.size.pt, 12)
            self.assertTrue(any("Normalize spacing" in change["description"] for change in result["changes"]))


if __name__ == "__main__":
    unittest.main()
