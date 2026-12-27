import json
import sys
import unittest
from pathlib import Path
from tempfile import mkdtemp
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from build import build
from format_doc import prepare, release
from rules import validate_spec, read_json


class SkillTest(unittest.TestCase):
    def setUp(self):
        runs = ROOT / ".runs"
        runs.mkdir(exist_ok=True)
        self.dest = Path(mkdtemp(dir=runs))
        self.spec = json.loads((ROOT / "tests/brief.json").read_text(encoding="utf-8"))

    def test_invalid_before_output(self):
        for changes in ({"name": "../a"}, {"name": "com1"}, {"basis": {}},
                        {"styles": {"body": {"size_pt": -3}}}, {"extra": "x"},
                        {"assets": ["../file.png"]}, {"scope": "a\n---\nx"}):
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                validate_spec(self.spec | changes)

    def test_duplicate_rule_and_unused_sources(self):
        path = self.dest / "conflict.json"
        path.write_text('{"body": 12, "body": 10}', encoding="utf-8")
        with self.assertRaises(ValueError):
            read_json(path)
        self.spec["basis"]["styles.title.typo"] = ["明文", "第1条"]
        with self.assertRaises(ValueError):
            validate_spec(self.spec)

    @patch("format_doc.render", side_effect=RuntimeError("无渲染器"))
    @patch("rules.missing_fonts", return_value=[])
    def test_does_not_silently_skip_unknown_style(self, _fonts, _render):
        from docx import Document
        doc = Document()
        doc.styles.add_style("未映射的报价", 1)
        doc.add_paragraph("稿件内容", "未映射的报价")
        path = self.dest / "quote.docx"
        doc.save(path)
        pkg = build(self.spec, self.dest)
        out = self.dest / "stage"
        report = prepare(pkg, path, out)
        self.assertIn("未映射的报价", report["review"]["docx"]["roles"])
        with self.assertRaises(ValueError):
            release(pkg, out, {"content": "核对过", "layout": "核对过"})

    @patch("format_doc.render", side_effect=RuntimeError("无渲染器"))
    @patch("rules.missing_fonts", return_value=[])
    def test_changed_output_not_released(self, _fonts, _render):
        pkg = build(self.spec, self.dest)
        src = self.dest / "input.txt"
        src.write_text("原稿", encoding="utf-8")
        out = self.dest / "check"
        report = prepare(pkg, src, out)
        with (out / "result.docx").open("ab") as f:
            f.write(b"x")
        with self.assertRaisesRegex(ValueError, "已变动"):
            release(pkg, out, {k: "已核对" for k in report["review"]["docx"]})
        self.assertFalse((out / "delivery").exists())

    def test_build_standalone_and_no_overwrite(self):
        skill = build(self.spec, self.dest)
        self.assertTrue((skill / "scripts/format_doc.py").is_file())
        self.assertFalse((skill / "scripts/build.py").exists())
        self.assertEqual(list(skill.rglob("*.docx")), [])
        with self.assertRaises(FileExistsError):
            build(self.spec, self.dest)

    def test_blocked(self):
        self.spec["styles"]["body"]["east_asia"] = "AbsentFont-907532"
        self.spec["assets"] = ["seal.png"]
        self.spec["basis"]["assets"] = ["明文", "规范第1条"]
        pkg = build(self.spec, self.dest)
        out = self.dest / "blocked"
        report = prepare(pkg, ROOT / "tests/brief.json", out)
        self.assertIn("AbsentFont-907532", str(report["blocked"]))
        self.assertIn("seal.png", str(report["blocked"]))
        self.assertFalse(list(out.glob("*.docx")))
        with self.assertRaises(ValueError):
            release(pkg, out, {})

    @patch("format_doc.render", side_effect=RuntimeError("未找到导出工具"))
    @patch("rules.missing_fonts", return_value=[])
    def test_docx_independent(self, _fonts, _render):
        pkg = build(self.spec, self.dest)
        src = self.dest / "input.txt"
        src.write_text("数量 17，金额 12.36 元。", encoding="utf-8")
        out = self.dest / "inspect"
        report = prepare(pkg, src, out)
        self.assertFalse(report["blocked"]["docx"])
        self.assertTrue(report["blocked"]["pdf"])
        self.assertIn("independent", report["review"]["docx"])
        with self.assertRaises(ValueError):
            release(pkg, out, {"content": "已比对原稿", "layout": "版式已核对"})
        with self.assertRaises(ValueError):
            release(pkg, out, {})
        ok = {key: "测试复核通过" for key in report["review"]["docx"]}
        release(pkg, out, ok)
        self.assertTrue((out / "delivery/result.docx").exists())
        self.assertFalse((out / "delivery/result.pdf").exists())
        with self.assertRaises(FileExistsError):
            release(pkg, out, ok)
        with self.assertRaises(FileExistsError):
            prepare(pkg, src, out)

    @patch("format_doc.audit_pdf", return_value=([], {"pages": 1, "word_issues": []}))
    @patch("format_doc.render", side_effect=lambda doc, pdf: pdf.write_bytes(b"test"))
    @patch("rules.missing_fonts", return_value=[])
    def test_visual_review_required(self, *_):
        pkg = build(self.spec, self.dest)
        src = self.dest / "input.txt"
        src.write_text("验收", encoding="utf-8")
        out = self.dest / "check"
        prepare(pkg, src, out)
        review = {"content": "正文一致", "layout": "版式符合"}
        with self.assertRaises(ValueError):
            release(pkg, out, review)
        files = release(pkg, out, review | {"visual": "已逐页复核"})
        self.assertEqual(len(files), 2)


if __name__ == "__main__":
    unittest.main()
