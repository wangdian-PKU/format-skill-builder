import io
import json
import os
import sys
import unittest
from pathlib import Path

import reportlab
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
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

    def check(self, text='Report 12.8', *, doc=None, font='Vera', expected='Bitstream Vera Sans', x=30):
        stream = io.BytesIO()
        pdfmetrics.registerFont(TTFont('Vera', str(Path(reportlab.__file__).parent / 'fonts/Vera.ttf')))
        canvas = Canvas(stream, pagesize=(300, 200))
        canvas.setFont(font, 12)
        for n, line in enumerate(text.split('\n')):
            canvas.drawString(x, 160 - 18 * n, line)
        canvas.showPage()
        canvas.save()
        stream.seek(0)
        if doc is None:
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

    def test_numeric_context_and_wrapping(self):
        doc = Document()
        doc.add_paragraph('A 12.8 B 30.4')
        errors, report = self.check('Header 2026\nA 12.8\nB 30.4\n1', doc=doc)
        self.assertFalse(errors)
        self.assertNotIn('review', report)
        errors, report = self.check('A 30.4 B 12.8', doc=doc)
        self.assertIn('数字', errors)
        self.assertTrue(report['word_issues'])

    def test_table_values_stay_with_their_labels(self):
        doc = Document()
        table = doc.add_table(rows=2, cols=2)
        for cell, text in zip(table._cells, ('A', '12', 'B', '30')):
            cell.text = text
        self.assertIn('数字', self.check('A 30\nB 12', doc=doc)[0])
        errors, report = self.check('A 12\nB 30', doc=doc)
        self.assertFalse(errors)
        self.assertNotIn('review', report)
        for ambiguous in ('A B\n12 30', 'A 30 12\nB 12 30'):
            errors, report = self.check(ambiguous, doc=doc)
            self.assertFalse(errors)
            self.assertIn('段', report['review'])

    def test_static_text_around_simple_and_complex_fields(self):
        doc = Document()
        p = doc.add_paragraph('Report 12.8 ')
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), 'REF section')
        p._p.append(field)
        p.add_run(' for ')
        for kind in ('begin', 'separate', 'end'):
            marker = OxmlElement('w:fldChar')
            marker.set(qn('w:fldCharType'), kind)
            p.add_run()._r.append(marker)
            if kind == 'begin':
                instr = OxmlElement('w:instrText')
                instr.text = 'PAGE'
                p.add_run()._r.append(instr)
            elif kind == 'separate':
                p.add_run('999')
        p.add_run(' units 40')
        valid = 'Report 12.8 8 for 1 units 40'
        errors, report = self.check(valid, doc=doc)
        self.assertFalse(errors)
        self.assertNotIn('review', report)
        self.assertIn('数字', self.check(valid.replace('12.8', '67.9'), doc=doc)[0])
        self.assertIn('数字', self.check(valid.replace('40', '45'), doc=doc)[0])
        self.assertIn('字体', self.check(valid, doc=doc, expected='Arial')[0])

    def test_number_joined_to_numeric_field_requires_review(self):
        doc = Document()
        p = doc.add_paragraph('ID 2026')
        field = OxmlElement('w:fldSimple')
        field.set(qn('w:instr'), 'SEQ item')
        p._p.append(field)
        errors, report = self.check('ID 2026001', doc=doc)
        self.assertFalse(errors)
        self.assertIn('域', report['review'])
        self.assertIn('数字', self.check('ID 3099001', doc=doc)[0])

    def test_field_can_span_paragraphs_but_not_headers(self):
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = 'Header 2026'
        p = doc.add_paragraph('Start ')
        begin = OxmlElement('w:fldChar')
        begin.set(qn('w:fldCharType'), 'begin')
        p.add_run()._r.append(begin)
        doc.add_paragraph('cached contents 999')
        self.assertIn('域', self.check('Header 2026\nStart 1', doc=doc)[1]['review'])
        self.assertIn('数字', self.check('Header 2025\nStart 1', doc=doc)[0])
        p = doc.add_paragraph()
        end = OxmlElement('w:fldChar')
        end.set(qn('w:fldCharType'), 'end')
        p.add_run()._r.append(end)
        p.add_run(' End 42')
        errors, report = self.check('Header 2026\nStart 1\nEnd 42', doc=doc)
        self.assertFalse(errors)
        self.assertNotIn('review', report)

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
