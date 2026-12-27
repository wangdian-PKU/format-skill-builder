"""Read local manuscripts without updating fields or following linked resources."""

import re
import subprocess
from copy import deepcopy
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from urllib.parse import unquote
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree


def _check_fields(root):
    fields = [f.get(qn("w:instr"), "") for f in root.iter(qn("w:fldSimple"))]
    # A single field instruction may span several runs.
    fragments = []
    for node in root.iter(qn("w:instrText"), qn("w:fldChar")):
        if node.tag == qn("w:fldChar"):
            fields.append("".join(fragments))
            fragments.clear()
        else:
            fragments.append(node.text or "")
    fields.append("".join(fragments))
    for field in fields:
        if re.search(r"(?i)^\s*(DDE(?:AUTO)?|LINK|INCLUDE(?:PICTURE|TEXT)?|IMPORT|DATABASE|RD|MACROBUTTON)\b", field):
            raise ValueError("检测到外部数据或活动域，请先在安全副本中转为静态内容")
        if re.match(r'(?i)^\s*HYPERLINK\s+(?!"?(?:https?://|mailto:|\\l\b))', field):
            raise ValueError("超链接域的目标不是网页、邮件地址或文内书签")


def _docx(data):
    with ZipFile(BytesIO(data)) as package:
        entries = package.infolist()
        if len(entries) > 10000 or sum(e.file_size for e in entries) > 256 * 1024**2:
            raise ValueError("DOCX 解压后超出 256 MiB 或条目过多，请拆分文稿")
        seen = set()
        for entry in entries:
            name = unquote(entry.filename).lower()
            if name in seen or name.startswith("/") or "\\" in name or ".." in name.split("/"):
                raise ValueError("DOCX 内部路径异常")
            seen.add(name)
            if "vbaproject" in name or name.startswith(("word/activex/", "word/embeddings/")):
                raise ValueError("含宏或嵌入对象，请先提供无宏的原生文稿")
            if not name.endswith((".xml", ".rels", ".vml")):
                continue
            root = etree.fromstring(package.read(entry), etree.XMLParser(resolve_entities=False, no_network=True))
            if root.getroottree().docinfo.doctype:
                raise ValueError("不接受含 DTD 的文稿")
            if name.endswith(".rels"):
                for rel in root:
                    if rel.get("TargetMode") == "External" and not (
                        rel.get("Type", "").endswith("/hyperlink")
                        and re.match(r"(?i)^(https?://|mailto:)", rel.get("Target", ""))
                    ):
                        raise ValueError("文稿含外部资源，请将获准使用的图片等素材嵌入副本")
            elif name == "[content_types].xml":
                if any("macroenabled" in el.get("ContentType", "").lower() for el in root):
                    raise ValueError("含宏的文件不能自动排版")
            elif name.startswith("word/"):
                if root.find(".//" + qn("w:altChunk")) is not None:
                    raise ValueError("含外插文档，请先转换为原生段落和表格")
                _check_fields(root)
    return Document(BytesIO(data))


def _convert(text, source):
    if re.search(r"(?i)<\s*(?:img|picture|video|audio|iframe|script|object|embed|svg|canvas|form|base|link)\b", text):
        raise ValueError("含图片、脚本或外部资源，请在本地核对并重建可编辑 DOCX")
    try:
        result = subprocess.run(
            ["pandoc", "--sandbox", "--fail-if-warnings", "-f", source, "-t", "docx", "-o", "-"],
            input=text.encode(), capture_output=True, timeout=60,
        )
    except FileNotFoundError as exc:
        raise FileNotFoundError("导入 Markdown 或 HTML 需要 Pandoc，请提供该工具或可编辑 DOCX") from exc
    if result.returncode:
        raise ValueError("Pandoc 无法安全完整导入，请核对外部资源、图片或特殊语法后在本地重建 DOCX")
    return _docx(result.stdout)


def _pdf(data):
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise ValueError("导入 PDF 需要 pypdf，请使用具备该依赖的环境或提供可编辑 DOCX") from exc

    reader = PdfReader(BytesIO(data))
    if reader.is_encrypted or not reader.pages:
        raise ValueError("PDF 加密或无可读页面，请提供可读取的原稿")
    doc = Document()
    for index, page in enumerate(reader.pages, 1):
        message = f"PDF 第 {index} 页需在本地识别或重建，逐页核对后提供可编辑 DOCX"

        def check_operator(operator, *_):
            if operator in {b"Do", b"INLINE IMAGE", b"sh", b"S", b"s", b"f", b"f*", b"F", b"B", b"B*", b"b", b"b*"}:
                raise ValueError(message)

        text = page.extract_text(visitor_operand_before=check_operator)
        if not text.strip() or "\ufffd" in text or "\x00" in text or page.get("/Annots"):
            raise ValueError(message)
        for n, line in enumerate(text.splitlines()):
            p = doc.add_paragraph(line)
            if index > 1 and n == 0:
                p.paragraph_format.page_break_before = True
    return doc


def load_manuscript(path: Path):
    """Load editable content. A reconstructed PDF still needs page-by-page review."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix not in {".docx", ".md", ".markdown", ".html", ".htm", ".txt", ".pdf"}:
        raise ValueError("请提供 DOCX、Markdown、HTML、纯文本或 PDF")
    try:
        with path.open("rb") as f:
            data = f.read(100 * 1024**2 + 1)
        if len(data) > 100 * 1024**2 or not data:
            raise ValueError("原稿为空或超过 100 MiB，请检查或分卷")
        if suffix == ".docx":
            return _docx(data)
        if suffix == ".pdf":
            return _pdf(data)
        text = data.decode("utf-8-sig")
        if suffix != ".txt":
            # Disable typographic replacements so '--', quotes and '...' remain literal.
            return _convert(text, "html" if suffix.startswith(".htm") else "markdown-smart-raw_tex-raw_attribute")
        doc = Document()
        for line in text.splitlines():
            doc.add_paragraph(line)
        return doc
    except UnicodeDecodeError as exc:
        raise ValueError("无法按 UTF-8 解码，请确认原始编码后另存 UTF-8 副本") from exc
    except (FileNotFoundError, ValueError):
        raise
    except Exception as exc:
        raise ValueError(f"无法导入 {suffix}，请检查文件完整性、读取权限和依赖（{type(exc).__name__}）") from exc


def content_signature(doc):
    """Preserve ordered body XML, including fields, maths and links, plus related media."""
    body = deepcopy(doc.element.body)
    for node in list(body.xpath(".//w:sectPr | .//w:pPr | .//w:rPr | .//w:tblPr | .//w:tblGrid | .//w:trPr | .//w:tcPr")):
        parent = node.getparent()
        for keep in node.xpath("./w:vertAlign | ./w:gridSpan | ./w:vMerge | ./w:hMerge | ./w:tblCaption | ./w:tblDescription"):
            parent.append(keep)
        parent.remove(node)
    digest = sha256(etree.tostring(body, method="c14n", exclusive=True))
    for rid, rel in sorted(doc.part.rels.items()):
        kind = rel.reltype.rsplit("/", 1)[-1]
        if kind in {"hyperlink", "image", "chart", "footnotes", "endnotes", "comments", "diagramData"}:
            digest.update(rid.encode())
            digest.update(rel.target_ref.encode() if rel.is_external else rel.target_part.blob)
    return digest.hexdigest()
