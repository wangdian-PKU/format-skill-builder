import sys
import unittest
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from layout import apply_layout, check_layout, iter_roles, validate_layout


class LayoutTests(unittest.TestCase):
    def test_invalid(self):
        for spec in [
            {"page": {"top_cm": -2}}, {"page": {"width_cm": 0}},
            {"styles": {"body": {"bold": 1}}}, {"styles": {"heading10": {}}},
            {"styles": {"body": {"line_pt": 20, "line_multiple": 1}}},
            {"styles": {"body": {"lattin": "Arial"}}}, {"styles": {"table": {"size_pt": float("nan")}}},
            {"style_map": {"Custom": "unknown"}}, {"page_numbers": "arabic"},
            {"sections": [{"index": 1}, {"index": 1}]},
            {"sections": [{"index": 2, "start": -1}]}, {"table_style": "fancy"},
            {"page_numbers": "decimal", "styles": {"footer": {"align": "right"}}},
            {"styles": {"title": {"no_border": 1}}}, {"styles": {"body": {"color": "#D080C0"}}},
            {"styles": {"heading1": {"color": "1G3400"}}},
        ]:
            with self.subTest(spec=spec), self.assertRaises(ValueError):
                validate_layout(spec)

    def test_existing_content(self):
        d = Document()
        d.sections[0].footer.paragraphs[0].add_run("保密")
        with self.assertRaises(ValueError):
            apply_layout(d, {"page_numbers": "decimal"})
        self.assertEqual(d.sections[0].footer.paragraphs[0].text, "保密")
        with self.assertRaises(ValueError):
            apply_layout(d, {"sections": [{"index": 2, "start": 1}]})

    def test_decoration_overrides_are_explicit(self):
        d = Document()
        p = d.add_paragraph("标题", style="Title")
        link = OxmlElement("w:hyperlink")
        link.set(qn("w:anchor"), "target")
        link.append(p.add_run("链接")._r)
        p._p.append(link)
        color = p.runs[0]._r.get_or_add_rPr().get_or_add_color()
        color.set(qn("w:themeColor"), "accent1")
        original = p._p.xml
        apply_layout(d, {"styles": {"title": {"no_border": False}}})
        self.assertEqual(p._p.xml, original)
        spec = {"styles": {"title": {"no_border": True, "color": "0c0C0c"}}}
        apply_layout(d, spec)
        self.assertEqual(p.hyperlinks[0].fragment, "target")
        self.assertEqual(p.text, "标题链接")
        self.assertEqual(p._p.xpath(".//w:color/@w:val"), ["0C0C0C", "0C0C0C"])
        self.assertNotIn("themeColor", p._p.xml)
        self.assertEqual(p._p.xpath("./w:pPr/w:pBdr/*/@w:val"), ["nil"] * 6)
        self.assertEqual(check_layout(d, spec), [])
        p._p.xpath("./w:pPr/w:pBdr/w:bottom")[0].set(qn("w:val"), "single")
        color.set(qn("w:themeColor"), "accent1")
        self.assertEqual(len(check_layout(d, spec)), 2)

    def test_section_in_content_control(self):
        d = Document()
        d.add_section()
        p = d.paragraphs[0]._p
        control, content = OxmlElement("w:sdt"), OxmlElement("w:sdtContent")
        p.addprevious(control)
        control.append(content)
        content.append(p)
        self.assertEqual(len(d.sections), 1)
        spec = {"sections": [{"index": 2, "header_text": "第二节", "page": {"top_cm": 3}}]}
        apply_layout(d, spec)
        self.assertEqual(check_layout(d, spec), [])
        self.assertIn("第二节", d.sections[-1].header.paragraphs[0].text)
        self.assertIs(p.getparent(), content)
        self.assertIn("w:sectPr", p.xml)

    def test_local_footer_and_imported_styles(self):
        d = Document()
        d.styles.add_style("First Paragraph", 1)
        d.add_paragraph("首段", style="First Paragraph")
        d.add_section()
        spec = {"sections": [{"index": 1, "page_numbers": "decimal"}]}
        self.assertEqual(next(iter_roles(d, spec))[1], "body")
        apply_layout(d, spec)
        self.assertNotIn("PAGE", d.sections[1].footer._element.xml)
        self.assertEqual(check_layout(d, spec), [])

    def test_center_only_requested_footer(self):
        d = Document()
        apply_layout(d, {"page_numbers": "decimal"})
        d.sections[0].footer.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
        d.add_section()
        d.add_section()
        spec = {"sections": [{"index": 2, "page_numbers": "upperRoman"}]}
        apply_layout(d, spec)
        self.assertEqual([s.footer.paragraphs[0].alignment for s in d.sections],
                         [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT])
        self.assertEqual(check_layout(d, spec), [])

    def test_format_roundtrip(self):
        d = Document()
        h = d.add_heading("题名", 1)
        p = d.add_paragraph("单位 m")
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        r = p.add_run("2")
        r.font.superscript = True
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:asciiTheme"), "majorHAnsi")
        t = d.add_table(rows=2, cols=2)
        t.style = "Table Grid"
        t.cell(0, 1).text = "数据"
        d.add_section()
        spec = {"page": {"width_cm": 21, "height_cm": 29.7}, "table_style": "three_line",
                "styles": {"body": {"size_pt": 10.5, "first_line_pt": 21, "east_asia": "宋体",
                                    "latin": "Arial", "line_pt": 20},
                           "heading1": {"bold": True}, "table": {"align": "center"}},
                "sections": [{"index": 1, "page_numbers": "upperRoman", "start": 1},
                             {"index": 2, "page_numbers": "decimal", "start": 1,
                              "page": {"left_cm": 2.6}, "header_text": "示例"}]}
        before = d._element.xml
        self.assertTrue(check_layout(d, spec))
        self.assertEqual(before, d._element.xml)
        apply_layout(d, spec)
        self.assertTrue(h.runs[0].bold)
        self.assertEqual(p.paragraph_format.line_spacing_rule, WD_LINE_SPACING.EXACTLY)
        self.assertEqual(r.font.size.pt, 10.5)
        self.assertEqual(r.font.name, "Arial")
        self.assertNotIn("asciiTheme", r._r.xml)
        self.assertTrue(r.font.superscript)
        self.assertEqual(t.cell(0, 1).text, "数据")
        self.assertIn("tcBorders", t._tbl.xml)
        self.assertEqual(d.sections[1].header.paragraphs[0].text, "示例")
        self.assertAlmostEqual(d.sections[1].left_margin.cm, 2.6, places=2)
        self.assertIn("upperRoman", d.sections[0]._sectPr.xml)
        self.assertIn("PAGE", d.sections[1].footer._element.xml)
        stream = BytesIO()
        d.save(stream)
        d = Document(stream)
        self.assertEqual(check_layout(d, spec), [])
        d.paragraphs[1].runs[1].font.size = Pt(14)
        self.assertTrue(check_layout(d, spec))
        apply_layout(d, spec)
        self.assertEqual(check_layout(d, spec), [])

    def test_unmapped_style_and_other_objects(self):
        d = Document()
        p = d.add_paragraph("保留", style="Quote")
        original = p._p.xml
        apply_layout(d, {"styles": {"body": {"size_pt": 12}}})
        self.assertEqual(original, p._p.xml)
        apply_layout(d, {"styles": {"body": {"size_pt": 12}}, "style_map": {"Quote": "body"}})
        self.assertEqual(p.runs[0].font.size.pt, 12)
        d.sections[0].header.paragraphs[0].add_run()._r.append(OxmlElement("w:drawing"))
        with self.assertRaises(ValueError):
            apply_layout(d, {"header_text": "新页眉"})
