import io
import json
import os
import sys
import unittest
from pathlib import Path

import reportlab
from docx import Document
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from proof import audit_pdf, missing_fonts


class ProofTests(unittest.TestCase):
    def test_missing_font_and_aliases(self):
        self.assertEqual(missing_fonts(['NonexistentFont-20c0']), ['NonexistentFont-20c0'])
        if (Path(os.environ.get('WINDIR', '.')) / 'Fonts/simsun.ttc').is_file():
            self.assertEqual(missing_fonts(['宋体', 'SimSun']), [])

    def check(self, text='Report 12.8', *, font='Vera', expected='Bitstream Vera Sans', x=30):
        stream = io.BytesIO()
        pdfmetrics.registerFont(TTFont('Vera', str(Path(reportlab.__file__).parent / 'fonts/Vera.ttf')))
        canvas = Canvas(stream, pagesize=(300, 200))
        canvas.setFont(font, 12)
        canvas.drawString(x, 120, text)
        canvas.showPage()
        canvas.save()
        stream.seek(0)
        doc = Document()
        doc.add_paragraph('Report 12.8')
        spec = {'styles': {'body': {'east_asia': '宋体', 'latin': expected}}}
        errors, evidence = audit_pdf(stream, doc, spec)
        json.dumps(evidence)
        return '\n'.join(errors), evidence

    def test_reject_blank_clipped_or_altered(self):
        self.assertIn('空白', self.check('')[0])
        self.assertIn('越界', self.check(x=298)[0])
        self.assertIn('数字', self.check('Report 18.2')[0])
        self.assertIn('数字', self.check('Report -12.8')[0])
        self.assertIn('文本', self.check('Repor 12.8')[0])

    def test_reject_substitution_or_missing_embedding(self):
        errors, report = self.check(expected='Times New Roman')
        self.assertIn('字体', errors)
        self.assertTrue(report['word_issues'])
        errors, report = self.check(font='Helvetica', expected='Helvetica')
        self.assertIn('未嵌入', errors)
        self.assertEqual(report['word_issues'], [])

    def test_ignores_unused_fonts(self):
        errors, evidence = self.check()
        self.assertEqual(errors, '')
        self.assertEqual(evidence['pages'], 1)
        self.assertEqual(evidence['unembedded_fonts'], [])

    @unittest.skipUnless((Path(os.environ.get('WINDIR', '.')) / 'Fonts/simsun.ttc').is_file(),
                         'Windows SimSun needed for mixed-language rendering')
    def test_chinese_collection_and_latin_subsets(self):
        fonts = Path(os.environ['WINDIR']) / 'Fonts'
        stream = io.BytesIO()
        canvas = Canvas(stream)
        for name, filename, text, y in [('ZH', 'simsun.ttc', '报告', 120), ('EN', 'times.ttf', 'Area 6', 100)]:
            pdfmetrics.registerFont(TTFont(name, str(fonts / filename)))
            canvas.setFont(name, 12)
            canvas.drawString(50, y, text)
        canvas.save()
        stream.seek(0)
        doc = Document()
        doc.add_paragraph('报告 Area 6')
        spec = {'styles': {'body': {'east_asia': '宋体', 'latin': 'Times New Roman'}}}
        self.assertEqual(audit_pdf(stream, doc, spec)[0], [])
