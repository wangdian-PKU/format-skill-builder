import shutil
import sys
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Pt
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from intake import content_signature, load_manuscript


class IntakeTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        (ROOT / ".runs").mkdir(exist_ok=True)
        cls.work = Path(tempfile.mkdtemp(dir=ROOT / ".runs"))

    def path(self, suffix):
        return self.work / (self._testMethodName + suffix)

    def test_bad_package_and_external_content(self):
        bad = self.path(".docx")
        with ZipFile(bad, "x") as z:
            z.writestr("../word/document.xml", b"invalid")
        with self.assertRaises(ValueError):
            load_manuscript(bad)
        doc = Document()
        doc.part.relate_to("file:///unsafe", RT.IMAGE, is_external=True)
        external = self.path("-external.docx")
        doc.save(external)
        with self.assertRaisesRegex(ValueError, "外部"):
            load_manuscript(external)

    def test_split_field(self):
        doc = Document()
        p = doc.add_paragraph()
        for part in ["INCLUDE", "TEXT address"]:
            field = OxmlElement("w:instrText")
            field.text = part
            p.add_run()._r.append(field)
        path = self.path(".docx")
        doc.save(path)
        with self.assertRaisesRegex(ValueError, "域"):
            load_manuscript(path)

    def test_unsafe_parts(self):
        buf = BytesIO()
        Document().save(buf)
        for part in ("word/vbaProject.bin", "word/embeddings/object.bin", "word/activeX/activeX1.xml"):
            path = self.path("-" + part.split("/")[-1] + ".docx")
            with ZipFile(path, "x") as archive, ZipFile(buf) as package:
                for name in package.namelist():
                    archive.writestr(name, package.read(name))
                archive.writestr(part, b"")
            with self.assertRaisesRegex(ValueError, "含宏"):
                load_manuscript(path)

    def test_signature(self):
        doc = Document()
        doc.add_paragraph("原文")
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "1.03"
        image = BytesIO()
        Image.new("RGB", (6, 5)).save(image, "PNG")
        doc.add_picture(image)
        source = self.path(".docx")
        doc.save(source)
        doc = load_manuscript(source)
        snapshot = content_signature(doc)
        doc.sections[0].header.paragraphs[0].text = "页眉"
        doc.paragraphs[0].runs[0].font.size = Pt(13)
        changed = self.path("-restyled.docx")
        doc.save(changed)
        doc = load_manuscript(changed)
        self.assertEqual(snapshot, content_signature(doc))
        doc.tables[0].cell(0, 0).text = "1.04"
        self.assertNotEqual(snapshot, content_signature(doc))
        doc = load_manuscript(changed)
        next(iter(doc.part.package.image_parts))._blob = b"changed image content"
        self.assertNotEqual(snapshot, content_signature(doc))

    @unittest.skipUnless(shutil.which("pandoc"), "需要 Pandoc")
    def test_rich_text(self):
        for suffix, text in [(".md", "# 标题\n\n正文 -- ..."), (".html", "<h1>标题</h1><p>正文 -- ...</p>")]:
            path = self.path(suffix)
            path.write_text(text, encoding="utf-8")
            doc = load_manuscript(path)
            self.assertEqual([p.text for p in doc.paragraphs], ["标题", "正文 -- ..."])
            self.assertEqual(doc.paragraphs[0].style.style_id, "Heading1")
        for suffix, text in [("-image.md", "![img](file:///missing.png)"),
                             ("-script.html", "<script>anything()</script>")]:
            path = self.path(suffix)
            path.write_text(text, encoding="utf-8")
            with self.assertRaises(ValueError):
                load_manuscript(path)

    def test_text(self):
        path = self.path(".txt")
        path.write_text("甲\n\n乙", encoding="utf-8-sig")
        self.assertEqual([p.text for p in load_manuscript(path).paragraphs], ["甲", "", "乙"])

    def test_pdf(self):
        from reportlab.pdfgen.canvas import Canvas
        path = self.path(".pdf")
        pdf = Canvas(str(path))
        for label in ("Data 1", "Data 2"):
            pdf.drawString(40, 600, label)
            pdf.showPage()
        pdf.save()
        doc = load_manuscript(path)
        self.assertEqual([p.text for p in doc.paragraphs], ["Data 1", "Data 2"])
        self.assertTrue(doc.paragraphs[1].paragraph_format.page_break_before)
        path = self.path("-figure.pdf")
        pdf = Canvas(str(path))
        pdf.drawString(40, 600, "Data")
        pdf.line(40, 610, 200, 610)
        pdf.save()
        with self.assertRaisesRegex(ValueError, "重建"):
            load_manuscript(path)
