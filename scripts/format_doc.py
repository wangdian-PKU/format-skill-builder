"""生成待检稿。只有完成逐项复核后才另存交付文件。"""
import argparse
import hashlib
import json
import shutil
import subprocess
import sys
from pathlib import Path
from uuid import uuid4

from intake import content_signature, load_manuscript
from layout import apply_layout, check_layout, iter_roles
from proof import audit_pdf
from render import render
from rules import dependencies, preflight, read_json, validate_spec

ROOT = Path(__file__).resolve().parents[1]


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def specification(pkg):
    spec = read_json(pkg / "references/rules.json")
    validate_spec(spec)
    return spec


def prepare(pkg, source, out):
    spec = specification(pkg)
    out.mkdir(parents=True, exist_ok=False)
    word = dependencies(spec, pkg / "assets")
    pdf = []
    report = {"skill": spec["name"], "review_id": uuid4().hex,
              "rules_sha256": digest(pkg / "references/rules.json"),
              "blocked": {"docx": word, "pdf": pdf}, "review": {}, "sha256": {}}
    docx_path, pdf_path = out / "result.docx", out / "result.pdf"
    if not word:
        try:
            doc = load_manuscript(source)
            original = content_signature(doc)
            apply_layout(doc, spec)
            doc.save(docx_path)
            doc = load_manuscript(docx_path)
            if content_signature(doc) != original:
                word.append("正文、表格、公式、域或关联素材发生变化，请从原稿重新排版")
            word.extend(check_layout(doc, spec))
        except (OSError, ValueError, ImportError) as exc:
            word.append(str(exc))
    if not word:
        report["sha256"]["docx"] = digest(docx_path)
        try:
            report["renderer"] = render(docx_path, pdf_path)
            if digest(docx_path) != report["sha256"]["docx"]:
                word.append("渲染期间 Word 文件发生变化，请隔离输出目录后重试")
        except (OSError, ValueError, RuntimeError, ImportError, subprocess.TimeoutExpired) as exc:
            pdf.append(str(exc))
        if not pdf and not word:
            try:
                issues, report["proof"] = audit_pdf(pdf_path, doc, spec)
                pdf.extend(issues)
                word.extend(report["proof"].get("word_issues", []))
                if not issues:
                    report["sha256"]["pdf"] = digest(pdf_path)
            except Exception as exc:
                pdf.append(f"校样无法解析，请重新导出并核对字体和分页（{type(exc).__name__}）")
    if word:
        pdf.extend(issue for issue in word if issue not in pdf)
    else:
        checks = {"content": "比对原稿和可编辑稿，核对文字、数字、图表、公式、引文及顺序",
                  "layout": "核对所有适用规则、实际字体、分页、页眉页脚、目录和编号。无校样须提供独立证据"}
        unknown = sorted({p._p.style or "无样式" for p, role in iter_roles(doc, spec)
                          if role is None and p.text.strip()})
        if unknown:
            checks["roles"] = "以下原稿样式未映射，需逐类核实或补充映射再排版：" + "、".join(unknown)
        if source.suffix.lower() == ".pdf":
            checks["rebuild"] = "按原 PDF 每页核对重建结果，尤其是数字、符号和阅读顺序"
        if report.get("proof", {}).get("review"):
            checks["numbers"] = report["proof"]["review"]
        for name in spec.get("assets", []):
            checks["asset." + name] = "核对素材授权、使用位置及尺寸"
        for i, text in enumerate(spec.get("word_checks", [])):
            checks[f"word.{i}"] = text
        if pdf:
            checks["independent"] = "校样不可用，需另行核查 Word 的实际分页和字体，记录工具、页码及结果"
        else:
            checks["visual"] = "逐页查看校样，核对字体、图表、裁切、空白、跨页及页码，记录具体证据"
        report["review"]["docx"] = checks
        if not pdf:
            checks = {"visual": checks["visual"]}
            for i, text in enumerate(spec.get("pdf_checks", [])):
                checks[f"pdf.{i}"] = text
            report["review"]["pdf"] = checks
    (out / "report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


def release(pkg, out, review):
    report = read_json(out / "report.json")
    if not isinstance(review, dict) or any(not isinstance(v, str) or not v.strip() for v in review.values()):
        raise ValueError("复核记录应为已通过的检查编号与具体证据")
    if not report.get("review_id") or review.get("review_id") != report["review_id"]:
        raise ValueError("复核记录缺少本次检查的 review_id 或编号不符，请按本次报告重新复核")
    if digest(pkg / "references/rules.json") != report["rules_sha256"]:
        raise ValueError("排版规则已变化，请重新排版")
    missing = dependencies(specification(pkg), pkg / "assets")
    if missing:
        raise ValueError("；".join(missing))

    def reviewed(ext):
        required = report["review"].get(ext)
        return not report["blocked"][ext] and required and required.keys() <= review.keys()

    def verified_file(ext):
        path = out / ("result." + ext)
        if path.is_symlink() or not path.is_file() or digest(path) != report["sha256"].get(ext):
            raise ValueError(f"{ext} 文件已变动或缺失，须重新检查")
        return path

    if not reviewed("docx"):
        raise ValueError("存在未解决的硬性条件或复核项，详见 report.json")
    files = [verified_file("docx")]
    # Word 的逐页复核也依赖校样，即使 PDF 专项尚未通过。
    if "visual" in report["review"]["docx"]:
        pdf = verified_file("pdf")
        if reviewed("pdf"):
            files.append(pdf)
    delivery = out / "delivery"
    delivery.mkdir(exist_ok=False)
    for path in files:
        shutil.copyfile(path, delivery / path.name)
    return [str(delivery / path.name) for path in files]


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    mode = cli.add_mutually_exclusive_group(required=True)
    mode.add_argument("--preflight", action="store_true")
    mode.add_argument("--source", type=Path)
    mode.add_argument("--release", type=Path)
    cli.add_argument("--out", type=Path)
    cli.add_argument("--review", type=Path)
    args = cli.parse_args()
    if args.preflight:
        result = preflight(specification(ROOT), ROOT / "assets")
        failed = any(result.values())
    elif args.source:
        if not args.out:
            cli.error("需要 --out 全新检查目录")
        result = prepare(ROOT, args.source, args.out)
        failed = any(result["blocked"].values())
    else:
        if not args.review:
            cli.error("需要 --review 已通过项目的复核证据.json")
        result = {"released": release(ROOT, args.release, read_json(args.review))}
        failed = len(result["released"]) < 2
        if failed:
            result["withheld"] = "PDF 未通过全部检查，请查看 report.json 和复核证据"
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 2 if failed else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (OSError, ImportError, ValueError, TypeError, KeyError) as exc:
        sys.exit(f"已暂停，请检查规则、依赖和输出位置。{exc}")
