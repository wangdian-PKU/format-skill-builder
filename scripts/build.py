"""只向新目录打包已确认的规则和可移植脚本。"""
import argparse
import json
import shutil
import sys
from pathlib import Path

from rules import preflight, read_json, validate_spec

ROOT = Path(__file__).resolve().parents[1]
RUNTIME = ("rules.py", "format_doc.py", "intake.py", "layout.py", "proof.py", "render.py")


def build(spec, output, assets=None):
    validate_spec(spec)
    pkg = output / spec["name"]
    pkg.mkdir(parents=True, exist_ok=False)
    for sub in ("scripts", "references"):
        (pkg / sub).mkdir()
    for name in RUNTIME:
        shutil.copyfile(ROOT / "scripts" / name, pkg / "scripts" / name)
    shutil.copyfile(ROOT / "references/workflow.md", pkg / "references/workflow.md")
    if assets and spec.get("assets"):
        from PIL import Image
        (pkg / "assets").mkdir()
        for name in spec["assets"]:
            path = assets / name
            if not path.is_file():
                continue
            if path.resolve().parent != assets.resolve():
                raise ValueError("素材必须来自授权目录")
            with Image.open(path, formats=["PNG", "JPEG"]) as im:
                if im.width * im.height > 40_000_000 or im.n_frames != 1:
                    raise ValueError("请提供尺寸合理的静态图片")
                im.load()
                im.info.clear()
                im.save(pkg / "assets" / name)
    (pkg / "references/rules.json").write_text(
        json.dumps(spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    desc = spec["scope"] + "。按该规范生成、改排或核验 Word 和 PDF 校样。只在明确指定或唯一匹配时使用。"
    entry = (ROOT / "references/entry.md").read_text(encoding="utf-8")
    (pkg / "SKILL.md").write_text(
        f"---\nname: {spec['name']}\ndescription: {json.dumps(desc, ensure_ascii=False)}\n---\n\n" + entry,
        encoding="utf-8")
    return pkg


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("spec", type=Path)
    mode = cli.add_mutually_exclusive_group(required=True)
    mode.add_argument("--out", type=Path, help="放置新技能的父目录")
    mode.add_argument("--preflight", action="store_true", help="只检查规则和必要条件")
    cli.add_argument("--assets", type=Path, help="明确授权打包的素材目录")
    args = cli.parse_args()
    try:
        spec = read_json(args.spec)
        if args.preflight:
            validate_spec(spec)
            result = preflight(spec, args.assets)
        else:
            pkg = build(spec, args.out, args.assets)
            result = {"package": str(pkg), **preflight(spec, pkg / "assets")}
        print(json.dumps(result, ensure_ascii=False))
        if args.preflight and any(result.values()):
            sys.exit(2)
    except (ValueError, OSError, TypeError, ImportError) as exc:
        sys.exit(f"打包或预检失败，请检查依赖、规则和新目录。{exc}")
