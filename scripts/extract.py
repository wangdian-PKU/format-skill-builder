"""Read local reference files. Evidence stays on stdout and is never a rule by itself."""
import argparse
import hashlib
import io
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile

MAX_BYTES = 50 * 1024 * 1024
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
FIELD_NAME = re.compile(r"\s*(PAGE|NUMPAGES|SECTIONPAGES|TOC|SEQ|STYLEREF|PAGEREF)\b", re.I)


def properties(node, tags):
    result = {}
    for tag in tags.split():
        el = node.find(W + tag)
        if el is not None:
            attrs = {k[len(W):]: v for k, v in el.items() if k.startswith(W)}
            result[tag] = attrs["val"] if set(attrs) == {"val"} else attrs or True
    return result


def formatting(node):
    if node is None:
        return {}
    return properties(node, "pStyle jc spacing ind keepNext keepLines pageBreakBefore outlineLvl snapToGrid "
                      "rStyle rFonts sz b i u color vertAlign vanish webHidden")


def docx_evidence(raw):
    from lxml import etree

    with ZipFile(io.BytesIO(raw)) as z:
        names = z.namelist()
        if len(names) > 4096 or len(names) != len(set(names)) or sum(x.file_size for x in z.infolist()) > 3 * MAX_BYTES:
            raise ValueError("DOCX 包过大或有重名部件")

        def part(name):
            if name not in names:
                return etree.Element("empty")
            parser = etree.XMLParser(load_dtd=False, resolve_entities=False, no_network=True, remove_comments=True)
            node = etree.fromstring(z.read(name), parser)
            if node.getroottree().docinfo.doctype:
                raise ValueError("不接受含 DTD 的 XML")
            return node

        doc = part("word/document.xml")
        if doc.tag != W + "document":
            raise ValueError("不支持的 DOCX 主文档")
        settings = properties(part("word/settings.xml"), "evenAndOddHeaders mirrorMargins")
        rels = {r.get("Id"): r.get("Target").removeprefix("/word/")
                for r in part("word/_rels/document.xml.rels")
                if r.get("TargetMode") != "External" and
                re.fullmatch(r"(?:/word/)?(?:header|footer)\d+\.xml", r.get("Target", ""))}
        styles, default_styles = {}, {}
        style_xml = part("word/styles.xml")
        for s in style_xml.iter(W + "style"):
            if s.get(W + "type") in {"paragraph", "character", "table"}:
                if s.get(W + "default") in ("1", "true", "on"):
                    default_styles[s.get(W + "type")] = s.get(W + "styleId")
                styles[s.get(W + "styleId")] = {
                    **properties(s, "name basedOn"),
                    **{k: v for child in s for k, v in formatting(child).items()}}
        defaults = [formatting(n) for n in style_xml.findall(f"{W}docDefaults/*/*")]
        formats = []
        ids = {}

        def fmt_id(props):
            key = json.dumps(props, sort_keys=True)
            if key not in ids:
                ids[key] = len(formats)
                formats.append(props)
            return ids[key]

        def hidden(props):
            seen = set()
            while props:
                if any(props.get(k) in (True, "true", "on", "1") for k in ("vanish", "webHidden")):
                    return True
                base = props.get("rStyle") or props.get("pStyle") or props.get("basedOn")
                if not base or base in seen:
                    break
                seen.add(base)
                props = styles.get(base)
            return False

        def paragraphs(root, sections=None):
            rows = []
            first, refs = 1, {}
            for el in root.iter(W + "p", W + "sectPr"):
                if any(a.tag in (W + "del", W + "moveFrom", W + "sectPrChange") for a in el.iterancestors()):
                    continue
                if el.tag == W + "sectPr":
                    if sections is None:
                        continue
                    for kind in ("header", "footer"):
                        for ref in el.findall(W + kind + "Reference"):
                            refs[kind + "_" + ref.get(W + "type", "default")] = rels.get(ref.get(RID))
                    attrs = properties(el, "pgSz pgMar pgNumType docGrid type titlePg")
                    cm = {k: round(int(v) * 2.54 / 1440, 2) for tag in ("pgSz", "pgMar")
                          for k, v in attrs.get(tag, {}).items() if k not in ("code", "orient") and v.lstrip("-").isdigit()}
                    sections.append({"section": len(sections) + 1, "paragraph_range": [first, len(rows)],
                                     "page_cm": cm, "references": refs.copy(), **attrs})
                    first = len(rows) + 1
                    continue
                props = formatting(el.find(W + "pPr"))
                style = props.get("pStyle", default_styles.get("paragraph"))
                text, runs, fields = [], {}, []
                if not hidden(styles.get(style)):
                    for r in el.iter(W + "r", W + "fldSimple"):
                        if next(r.iterancestors(W + "p")) != el or any(a.tag in (W + "del", W + "moveFrom") for a in r.iterancestors()):
                            continue
                        direct = formatting(r.find(W + "rPr"))
                        if hidden(direct):
                            continue
                        instr = r.get(W + "instr") or r.findtext(W + "instrText", "")
                        if match := FIELD_NAME.match(instr):
                            fields.append(match[1].upper())
                        content = "".join(t.text or "" for t in r.findall(W + "t"))
                        if content:
                            text.append(content)
                            runs[fmt_id(direct)] = None
                row = {"p": len(rows) + 1, "text": "".join(text), "style": style,
                       "format": fmt_id(props), "runs": list(runs)}
                if fields:
                    row["fields"] = fields
                rows.append(row)
            return rows

        sections = []
        body = paragraphs(doc, sections)
        referenced = {name for s in sections for name in s["references"].values() if name}
        parts = {name: paragraphs(part("word/" + name)) for name in sorted(referenced)}
        return {"paragraphs": body, "sections": sections, "headers_footers": parts, "settings": settings,
                "styles": styles, "defaults": defaults, "default_styles": default_styles, "formats": formats,
                "units": "page_cm 为厘米，其他数值保留 OOXML 原值。sz 为半磅，缩进和固定行距为 1/20 磅，auto 行距为 1/240 行。"}


def pdf_pages(raw):
    from pypdf import PdfReader

    reader = PdfReader(io.BytesIO(raw))
    if reader.is_encrypted or len(reader.pages) > 1000:
        raise ValueError("PDF 已加密或超过 1000 页")
    for n, page in enumerate(reader.pages, 1):
        hidden = False

        def inspect(op, args, cm, tm):
            nonlocal hidden
            if args and ((op == b"Tr" and args[0] in (3, 7)) or (op == b"BDC" and args[0] == "/OC")):
                hidden = True

        text = page.extract_text(visitor_operand_before=inspect).strip()
        yield {"page": n, "text": "" if hidden else text, "needs_ocr": hidden or not text}


def html_evidence(source):
    from lxml import html

    root = html.document_fromstring(source, parser=html.HTMLParser(remove_comments=True, no_network=True))
    invisible = re.compile(r"(display\s*:\s*none|visibility\s*:\s*hidden|opacity\s*:\s*0\s*(?:;|$))", re.I)

    def safe_css(body):
        declarations = []
        for rule in body.split(";"):
            key, _, value = rule.partition(":")
            if re.fullmatch(r"(?:font|line-height|text|margin|padding|border|page|size|color|width|height|break|background-color)(?:-[\w-]+)?", key.strip(), re.I):
                if re.fullmatch(r"""[\w\s#.%,'"-]+""", value):
                    declarations.append(rule.strip())
        return "; ".join(declarations)

    rules, hidden = {}, set()
    for block in root.xpath("//style"):
        for rule in (block.text or "").split("}"):
            selector, _, body = rule.rpartition("{")
            safe = safe_css(body)
            for s in selector.split(","):
                s = s.strip()
                if invisible.search(body):
                    hidden.update(re.findall(r"[.#]?[\w-]+", s))
                elif safe and re.fullmatch(r"(?:@page|[\w.# :>-]+)", s):
                    rules[s] = safe
    inline = []
    for el in list(root.iter("*")):
        tag = el.tag
        selectors = {tag, "#" + el.get("id", ""), *("." + c for c in el.get("class", "").split())}
        style = el.get("style", "")
        if (tag in ("head", "script", "style", "template", "noscript", "svg", "iframe", "object", "form")
                or el.get("hidden") is not None or el.get("aria-hidden", "").lower() == "true"
                or selectors & hidden or invisible.search(style)):
            if el is root:
                return {"text": "", "verify_render": True}
            el.drop_tree()
    for el in root.xpath("//*[@style]"):
        if safe := safe_css(el.get("style")):
            inline.append([el.sourceline, el.tag, safe])
    return {"text": "\n".join(t.strip() for t in root.itertext() if t.strip()),
            "inline": inline, "css": rules, "verify_render": True}


def inspect_source(name, raw):
    kind = Path(name).suffix.lower().lstrip(".")
    if not raw or len(raw) > MAX_BYTES:
        raise ValueError("空文件或超过 50 MiB")
    if kind == "docx":
        data = docx_evidence(raw)
    elif kind == "pdf":
        data = {"pages": list(pdf_pages(raw))}
    elif kind in ("html", "htm"):
        data = html_evidence(raw.decode("utf-8-sig"))
    elif kind in ("txt", "md", "markdown"):
        data = {"lines": [[n, t] for n, t in enumerate(raw.decode("utf-8-sig").splitlines(), 1) if t.strip()]}
    elif kind in ("jpg", "jpeg", "png", "bmp", "webp", "tif", "tiff"):
        from PIL import Image
        with Image.open(io.BytesIO(raw)) as im:
            data = {"pixels": im.size, "needs_ocr": True}
            im.verify()
    else:
        raise ValueError("不支持该规范格式")
    return {"file": Path(name).name, "sha256": hashlib.sha256(raw).hexdigest(), "kind": kind, **data}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="从本地规范中提取候选证据。输出只供本次分析，不要转存到技能包。")
    parser.add_argument("sources", type=Path, nargs="+")
    evidence = []
    for path in parser.parse_args().sources:
        try:
            if not path.is_file() or path.stat().st_size > MAX_BYTES:
                raise ValueError("请选择不超过 50 MiB 的本地文件")
            with path.open("rb") as f:
                evidence.append(inspect_source(path.name, f.read(MAX_BYTES + 1)))
        except Exception as exc:
            reason = str(exc) if type(exc) is ValueError else type(exc).__name__
            parser.error(f"{path.name} 读取失败，{reason}。请检查文件格式、UTF-8 编码和完整性。")
    sys.stdout.reconfigure(encoding="utf-8")
    json.dump(evidence, sys.stdout, ensure_ascii=False)
