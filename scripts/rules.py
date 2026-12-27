"""生成器和排版包使用相同的规则校验。"""
import importlib.util
import json
import os
import re
import shutil
from io import BytesIO
from pathlib import PureWindowsPath

from layout import validate_layout
from proof import missing_fonts


def read_json(path):
    def unique(pairs):
        obj = dict(pairs)
        if len(obj) != len(pairs):
            raise ValueError("JSON 含重复键，须先解决冲突")
        return obj

    return json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=unique)


def validate_spec(spec):
    if not isinstance(spec, dict):
        raise ValueError("规则必须为一个 JSON 对象")
    json.dumps(spec, allow_nan=False)
    name, scope = spec.get("name"), spec.get("scope")
    if (not isinstance(name, str) or not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", name)
            or len(name) > 64 or PureWindowsPath(name).is_reserved()):
        raise ValueError("名称必须是可移植的小写英文、数字和单连字符，最长 64 字符")
    if not isinstance(scope, str) or not scope.strip() or len(scope) > 240 or not scope.isprintable() or any(c in scope for c in "<>"):
        raise ValueError("请提供一行清晰的适用范围（最多 240 字）")
    data = set(spec) - {"name", "scope", "basis"}
    unknown = data - {"page", "styles", "sections", "style_map", "header_text", "page_numbers",
                      "table_style", "assets", "word_checks", "pdf_checks"}
    if unknown or not data:
        raise ValueError(f"未识别的字段或缺少规则 {sorted(unknown)}")
    validate_layout(spec)
    for group in ("assets", "word_checks", "pdf_checks"):
        if group not in spec:
            continue
        items = spec[group]
        if not isinstance(items, list) or not items or not all(isinstance(x, str) and x.strip() for x in items):
            raise ValueError(f"{group} 应为非空字符串数组")
        if len(set(x.casefold() for x in items)) != len(items):
            raise ValueError(f"{group} 含重复项")
    for asset in spec.get("assets", []):
        if not re.fullmatch(r"[\w-]+\.(?:png|jpe?g)", asset, re.I) or PureWindowsPath(asset).is_reserved():
            raise ValueError("素材仅支持安全的 PNG/JPG 文件名，不接受路径")
    basis = spec.get("basis")
    if not isinstance(basis, dict) or not basis:
        raise ValueError("缺少规则出处 basis")

    # 样式名可以含句点，只有实际经过的 JSON 节点才是祖先。
    def paths(value, ancestors):
        if not isinstance(value, (dict, list)):
            yield ancestors
            return
        items = value.items() if isinstance(value, dict) else enumerate(value)
        for key, child in items:
            yield from paths(child, [*ancestors, f"{ancestors[-1]}.{key}"])

    leaves = [path for key in sorted(data) for path in paths(spec[key], [key])]
    nodes = {key for path in leaves for key in path}
    for key, item in basis.items():
        if key not in nodes:
            raise ValueError(f"出处未对应任何规则 {key}")
        if (not isinstance(item, list) or len(item) != 2 or item[0] not in ("明文", "样例", "偏好", "默认")
                or not isinstance(item[1], str) or not item[1].strip()):
            raise ValueError(f"{key} 须标注来源类型和具体位置")
    for path in leaves:
        if basis.keys().isdisjoint(path):
            raise ValueError(f"缺少出处 {path[-1]}")


def read_asset(assets, name):
    """缺项可留待补齐，已有素材须能安全打包。"""
    if not assets:
        return None
    path = assets / name
    if assets.is_symlink() or path.is_symlink() or path.resolve().parent != assets.resolve():
        raise ValueError(f"素材 {name} 必须直接来自授权目录，不能使用符号链接")
    if not path.is_file():
        return None
    try:
        from PIL import Image
    except ImportError as exc:
        raise ValueError(f"核验素材 {name} 需要 Pillow") from exc
    try:
        with Image.open(path, formats=["PNG", "JPEG"]) as image:
            if image.width * image.height > 40_000_000 or getattr(image, "n_frames", 1) != 1:
                raise ValueError(f"素材 {name} 须为不超过 4000 万像素的静态图片")
            image.load()
            image.info.clear()
            data = BytesIO()
            image.save(data, format="PNG" if path.suffix.lower() == ".png" else "JPEG")
            return data.getvalue()
    except (OSError, SyntaxError, Image.DecompressionBombError) as exc:
        raise ValueError(f"素材 {name} 无法读取或保存，请检查 PNG/JPEG 文件") from exc


def dependencies(spec, assets):
    fonts = {style[k] for style in spec.get("styles", {}).values()
             for k in ("east_asia", "latin") if k in style}
    missing = missing_fonts(sorted(fonts)) if fonts else []
    issues = [f"缺必用字体 {f}。请通过授权渠道配置后重检，禁止用近似字体代替" for f in missing]
    for name in spec.get("assets", []):
        try:
            if read_asset(assets, name) is None:
                issues.append(f"缺必要素材 {name}。请取得获准复用的原图后重新打包")
        except ValueError as exc:
            issues.append(str(exc))
    return issues


def preflight(spec, assets):
    pdf = []
    if importlib.util.find_spec("pdfplumber") is None:
        pdf.append("缺 pdfplumber，请使用具备该依赖的环境核查校样")
    if os.name == "nt":
        import winreg
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
                pass
        except FileNotFoundError:
            pdf.append("未找到 Word 自动化接口，请检查 Office 位数与注册")
        if importlib.util.find_spec("win32com") is None:
            pdf.append("缺 pywin32，请使用具备该依赖的环境导出")
    elif not shutil.which("soffice"):
        pdf.append("缺 LibreOffice 的 soffice，请在有此工具的环境导出")
    return {"missing": dependencies(spec, assets), "pdf_dependencies": pdf}
