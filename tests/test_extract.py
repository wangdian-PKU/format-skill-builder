import hashlib
import io
import sys
import unittest
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PIL import Image
from pypdf import PdfWriter

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from extract import inspect_source


class ExtractTests(unittest.TestCase):
    def test_pku_sources_if_available(self):
        folder = Path(__file__).resolve().parents[2]
        guide = folder / "北京大学学位论文写作指南.pdf"
        template = folder / "原始硕士研究生学位论文格式模板（2021）.docx"
        if not (guide.is_file() and template.is_file()):
            self.skipTest("未提供本地北大对照材料")
        pages = inspect_source(guide.name, guide.read_bytes())["pages"]
        body = "".join(pages[7]["text"].split()).split("1.7.2")[-1].split("1.7.3")[0]
        for token in ("12pt", "宋体", "TimesNewRoman", "固定值20磅"):
            self.assertIn(token, body)
        layout = "".join(pages[11]["text"].split())
        for token in ("页眉距边界2.0cm", "页脚距边界1.75cm", "奇偶页不同", "罗马数字", "第一章", "阿拉伯数字"):
            self.assertIn(token, layout)
        data = inspect_source(template.name, template.read_bytes())
        normal = data["styles"][data["default_styles"]["paragraph"]]
        self.assertEqual(normal["rFonts"]["eastAsia"], "宋体")
        self.assertEqual(normal["rFonts"]["ascii"], "Times New Roman")
        sections = data["sections"]
        self.assertEqual([s["page_cm"]["header"] for s in sections], [1.5, 1.5, 2.0, 2.0])
        self.assertEqual({s["page_cm"]["footer"] for s in sections}, {1.75})
        self.assertTrue(data["settings"]["evenAndOddHeaders"])
        self.assertEqual(sections[2]["pgNumType"], {"fmt": "upperRoman", "start": "1"})
        self.assertEqual(sections[3]["pgNumType"], {"start": "1"})
        footer = sections[3]["references"]["footer_default"]
        self.assertIn("PAGE", data["headers_footers"][footer][0]["fields"])
        # 模板提前在缩略词表重启页码，不能把节号直接当成正文起点。
        start = sections[3]["paragraph_range"][0]
        self.assertEqual(data["paragraphs"][start - 1]["text"], "缩略词表")
        self.assertTrue(any(p["text"].startswith("第一章") for p in data["paragraphs"][start:]))

    def test_invalid(self):
        with self.assertRaises(BadZipFile):
            inspect_source("broken.docx", b"no")
        with self.assertRaises(ValueError):
            inspect_source("program.exe", b"no")
        buf = io.BytesIO()
        with ZipFile(buf, "w") as package:
            package.writestr("word/document.xml", '<!DOCTYPE a [<!ENTITY e "hidden">]><a>&e;</a>')
        with self.assertRaises(ValueError):
            inspect_source("bad.docx", buf.getvalue())

    def test_template(self):
        doc = Document()
        doc.sections[0].header_distance = Cm(1.5)
        doc.sections[0].header.paragraphs[0].text = "封面页眉"
        field = OxmlElement("w:fldSimple")
        field.set(qn("w:instr"), "PAGE")
        doc.sections[0].footer.paragraphs[0]._p.append(field)
        p = doc.add_paragraph("封面")
        p.add_run("不公开").font.hidden = True
        doc.add_section().header_distance = Cm(2)
        doc.add_heading("正文", 1).runs[0].font.size = Pt(14)
        buf = io.BytesIO()
        doc.save(buf)
        data = inspect_source("a.docx", buf.getvalue())
        self.assertEqual(data["sha256"], hashlib.sha256(buf.getvalue()).hexdigest())
        self.assertEqual([s["page_cm"]["header"] for s in data["sections"]], [1.5, 2.0])
        self.assertNotIn("不公开", str(data))
        self.assertIn("封面页眉", str(data["headers_footers"]))
        self.assertIn("PAGE", str(data["headers_footers"]))
        p = data["paragraphs"][-1]
        self.assertEqual(data["styles"][p["style"]]["name"], "heading 1")
        self.assertEqual(data["formats"][p["runs"][0]]["sz"], "28")

    def test_html(self):
        source = """<head><style>.hide{display:none}</style></head><!-- hidden -->
        <p style="font-size:12pt" onclick="hidden()">应保留</p><script>hidden()</script>
        <p class="hide">hidden</p><article hidden>hidden</article>
        <div style="background-image:url(https://hidden.invalid/);color:black">示例</div>
        <div style="display: none">hidden</div><img src="https://hidden.invalid/">"""
        data = inspect_source("a.html", source.encode())
        self.assertIn("应保留", str(data))
        self.assertIn("12pt", str(data))
        self.assertNotIn("hidden", str(data))
        self.assertNotIn("hidden", str(inspect_source("a.html", b"<html hidden><body>hidden</body></html>")))

    def test_blank_pdf_and_text(self):
        writer = PdfWriter()
        writer.add_blank_page(200, 300)
        buf = io.BytesIO()
        writer.write(buf)
        self.assertTrue(inspect_source("scan.pdf", buf.getvalue())["pages"][0]["needs_ocr"])
        self.assertEqual(inspect_source("a.md", b"one\n\ntwo")["lines"][-1], [3, "two"])
        buf = io.BytesIO()
        Image.new("RGB", (32, 24)).save(buf, "PNG")
        self.assertTrue(inspect_source("photo.png", buf.getvalue())["needs_ocr"])


if __name__ == "__main__":
    unittest.main()
