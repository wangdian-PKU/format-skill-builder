"""Apply explicit DOCX layout properties and verify them after reopening."""

import re
from copy import deepcopy

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.section import Section
from docx.shared import Cm
from docx.text.paragraph import Paragraph

ROLES = {"title", "body", "caption", "table", "header", "footer",
         *(f"heading{i}" for i in range(1, 10))}
PAGE = {"width_cm", "height_cm", "left_cm", "right_cm", "top_cm", "bottom_cm",
        "header_cm", "footer_cm"}
ALIGN = {"left": "left", "right": "right", "center": "center", "justify": "both"}
NUMBERS = ("decimal", "upperRoman", "lowerRoman")


def _require(condition, key):
    if not condition:
        raise ValueError(f"无效排版参数或冲突的设置：{key}")


def _number(value):
    return type(value) in (int, float) and -32768 <= value <= 32767


def _text(value):
    return isinstance(value, str) and value.strip() and not re.search(r"[\x00-\x1f]", value)


def validate_layout(spec):
    _require(isinstance(spec, dict), "spec")
    styles, aliases = spec.get("styles", {}), spec.get("style_map", {})
    _require(isinstance(styles, dict) and styles.keys() <= ROLES, "styles")
    _require(isinstance(aliases, dict) and all(_text(k) and isinstance(v, str) and v in ROLES
                                              for k, v in aliases.items()), "style_map")
    for role, style in styles.items():
        _require(isinstance(style, dict) and not ("line_pt" in style and "line_multiple" in style), role)
        for key, value in style.items():
            if key in ("east_asia", "latin"):
                valid = _text(value)
            elif key in ("bold", "keep_next", "no_border"):
                valid = type(value) is bool
            elif key == "color":
                valid = isinstance(value, str) and re.fullmatch("[a-fA-F0-9]{6}", value)
            elif key == "align":
                valid = isinstance(value, str) and value in ALIGN
            elif key == "size_pt":
                valid = _number(value) and 1 <= value <= 1638 and value * 2 == round(value * 2)
            elif key in ("line_pt", "line_multiple"):
                valid = _number(value) and value >= (0.05 if key == "line_pt" else 1 / 240)
            else:
                valid = _number(value) and (key == "first_line_pt" or
                                              (key in ("before_pt", "after_pt") and value >= 0))
            _require(valid, f"styles.{role}.{key}")
    _require(spec.get("table_style", "three_line") == "three_line", "table_style")
    sections = spec.get("sections", [])
    _require(isinstance(sections, list), "sections")
    seen = set()
    for entry in [spec, *sections]:
        if entry is not spec:
            _require(isinstance(entry, dict) and entry.keys() <=
                     {"index", "page", "header_text", "page_numbers", "start"}, "sections")
            index = entry.get("index")
            _require(type(index) is int and index > 0 and index not in seen, "sections.index")
            seen.add(index)
            start = entry.get("start", 1)
            _require(type(start) is int and start >= 1, "sections.start")
        _require(entry.get("page_numbers", "decimal") in NUMBERS, "page_numbers")
        if "page_numbers" in entry:
            _require(styles.get("footer", {}).get("align", "center") == "center", "styles.footer.align")
        _require("header_text" not in entry or _text(entry["header_text"]), "header_text")
        page = entry.get("page", {})
        _require(isinstance(page, dict) and page.keys() <= PAGE, "page")
        for key, v in page.items():
            _require(_number(v) and 0 <= v <= 55.88 and
                     (key not in ("height_cm", "width_cm") or Cm(v).twips > 0), key)


def _w(name):
    return qn("w:" + name)


def iter_roles(doc, spec):
    """Yield paragraph/role pairs, including table cells, headers and footers."""
    aliases = spec.get("style_map", {})
    roles = {"normal": "body", "bodytext": "body", "正文": "body", "标题": "title", "题注": "caption",
             "firstparagraph": "body", "compact": "body", "tablecaption": "caption", "imagecaption": "caption"}
    roles.update({k: k for k in ROLES})
    names = {}
    default = None
    if any(r.reltype.endswith("/styles") for r in doc.part.rels.values()):
        names = {s.style_id: s.name for s in doc.styles if s.type == WD_STYLE_TYPE.PARAGRAPH}
        default = doc.styles.default(WD_STYLE_TYPE.PARAGRAPH)
    for p in doc._element.body.iter(_w("p")):
        style_id = p.style or (default.style_id if default is not None else "Normal")
        name = names.get(style_id) or style_id
        role = aliases.get(style_id) or aliases.get(name)
        if not role:
            if next(p.iterancestors(_w("tc")), None) is not None:
                role = "table"
            else:
                key = name.replace(" ", "").lower()
                role = roles.get(re.sub("^标题(?=[1-9]$)", "heading", key))
        yield Paragraph(p, doc), role
    seen = set()
    for ref in doc._element.body.xpath(".//w:sectPr/w:headerReference | .//w:sectPr/w:footerReference"):
        rid = ref.get(qn("r:id"))
        if rid in seen:
            continue
        seen.add(rid)
        part = doc.part.related_parts[rid]
        role = "header" if ref.tag == _w("headerReference") else "footer"
        for p in part.element.iter(_w("p")):
            yield Paragraph(p, part), role


def _child(parent, name):
    existing = parent.find(_w(name))
    if existing is not None:
        return existing
    factory = getattr(parent, "get_or_add_" + name, None)
    if factory:
        return factory()
    child = OxmlElement("w:" + name)
    successors = {
        "pgNumType": "cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange",
        "pBdr": "shd tabs snapToGrid spacing ind contextualSpacing mirrorIndents jc outlineLvl rPr sectPr pPrChange",
        "top": "left bottom right insideH insideV between bar",
        "left": "bottom right insideH insideV between bar",
        "bottom": "right insideH insideV between bar",
        "right": "insideH insideV between bar",
        "between": "bar",
        "snapToGrid": "spacing ind contextualSpacing mirrorIndents jc outlineLvl rPr sectPr pPrChange",
        "tblBorders": "shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange",
        "tcBorders": "shd noWrap tcMar textDirection tcFitText vAlign hideMark tcPrChange",
    }
    tags = {_w(k) for k in successors.get(name, "").split()}
    before = next((x for x in parent if x.tag in tags), None)
    if before is None:
        parent.append(child)
    else:
        before.addprevious(child)
    return child


def _paragraph(p, cfg, set_attrs):
    if cfg.get("no_border"):
        for edge in ("top", "left", "bottom", "right", "between", "bar"):
            set_attrs(p, "pPr/pBdr/" + edge, val="nil")
    if "align" in cfg:
        set_attrs(p, "pPr/jc", val=ALIGN[cfg["align"]])
    if "keep_next" in cfg:
        set_attrs(p, "pPr/keepNext", val=int(cfg["keep_next"]))
    if "first_line_pt" in cfg:
        n = round(20 * cfg["first_line_pt"])
        set_attrs(p, "pPr/ind", firstLine=n if n >= 0 else None,
                  hanging=-n if n < 0 else None, firstLineChars=None, hangingChars=None)
    for side in ("before", "after"):
        if side + "_pt" in cfg:
            set_attrs(p, "pPr/spacing", **{side: round(20 * cfg[side + "_pt"]),
                      side + "Lines": None, side + "Autospacing": 0})
    if "line_pt" in cfg or "line_multiple" in cfg:
        fixed = "line_pt" in cfg
        line = 20 * cfg["line_pt"] if fixed else 240 * cfg["line_multiple"]
        set_attrs(p, "pPr/spacing", line=round(line), lineRule="exact" if fixed else "auto")
        set_attrs(p, "pPr/snapToGrid", val=0)
    for r in p.iter(_w("r")):
        if next(r.iterancestors(_w("p"))) is not p:
            continue
        if "east_asia" in cfg:
            set_attrs(r, "rPr/rFonts", eastAsia=cfg["east_asia"], eastAsiaTheme=None)
        if "latin" in cfg:
            set_attrs(r, "rPr/rFonts", ascii=cfg["latin"], hAnsi=cfg["latin"], asciiTheme=None, hAnsiTheme=None)
        if "size_pt" in cfg:
            set_attrs(r, "rPr/sz", val=int(cfg["size_pt"] * 2))
        if "bold" in cfg:
            set_attrs(r, "rPr/b", val=int(cfg["bold"]))
        if "color" in cfg:
            set_attrs(r, "rPr/color", val=cfg["color"].upper(), themeColor=None, themeTint=None, themeShade=None)


def _three_line(table, set_attrs):
    rows = table.findall(_w("tr"))
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        set_attrs(table, "tblPr/tblBorders/" + edge,
                  val="single" if edge in ("top", "bottom") else "nil", sz=12, color="000000")
    for i, row in enumerate(rows):
        for cell in row.findall(_w("tc")):
            for edge in ("top", "left", "bottom", "right"):
                outer = (edge == "top" and i == 0) or (edge == "bottom" and i == len(rows) - 1)
                line = outer or (edge == "bottom" and i == 0)
                set_attrs(cell, "tcPr/tcBorders/" + edge, val="single" if line else "nil",
                          sz=12 if outer else 6, color="000000")


def _page_field(p, fmt):
    for kind in ("begin", "separate", "end"):
        field = OxmlElement("w:fldChar")
        field.set(_w("fldCharType"), kind)
        p.add_run()._r.append(field)
        if kind == "begin":
            instr = OxmlElement("w:instrText")
            instr.text = "PAGE"
            p.add_run()._r.append(instr)
        elif kind == "separate":
            p.add_run({"decimal": "1", "upperRoman": "I", "lowerRoman": "i"}[fmt])


def _margin_content(part, header, value):
    # Accessing .paragraphs on an undefined header silently creates a new part.
    while part is not None and part.is_linked_to_previous:
        part = part._prior_headerfooter
    if part is None:
        return None
    root = part._element
    if len(root) != 1 or len(part.paragraphs) != 1:
        raise ValueError("含表格或多个段落")
    p = part.paragraphs[0]
    if p._p.xpath("./*[not(self::w:pPr or self::w:r or self::w:fldSimple)] | "
                  "./w:r/*[not(self::w:rPr or self::w:t or self::w:fldChar or self::w:instrText)]"):
        raise ValueError("含需要保留的对象")
    if not p.text and not p._p.xpath(".//w:fldChar | .//w:instrText | .//w:fldSimple"):
        return None
    simple = p._p.xpath("./w:fldSimple/@w:instr")
    text = "".join(p._p.xpath("./w:r/w:instrText/text()"))
    if header and p.text == value and not simple and not text:
        return p
    kinds = p._p.xpath("./w:r/w:fldChar/@w:fldCharType")
    if not header and ((len(simple) == 1 and not text and not p.text) or
                       (not simple and kinds == ["begin", "separate", "end"]
                        and re.fullmatch(r"[0-9IVXLCDMivxlcdm]*", p.text))):
        if re.fullmatch(r"PAGE(?:\s+\\\*\s+MERGEFORMAT)?", (simple or [text])[0].strip(), re.I):
            return p
    raise ValueError("含既有文字或特殊域，禁止覆盖")


def _unlink(part, source):
    if part.is_linked_to_previous:
        part.is_linked_to_previous = False
        if source is not None:
            part._element.replace(part.paragraphs[0]._p, deepcopy(source._p))


def _layout(doc, spec, write):
    validate_layout(spec)
    errors = []

    def set_attrs(root, path, **values):
        node = root
        for tag in path.split("/"):
            node = _child(node, tag) if write else node.find(_w(tag))
            if node is None:
                errors.append(f"{location} 缺少 {path}")
                return
        for key, value in values.items():
            attr = _w(key)
            target = None if value is None else str(value)
            if node.get(attr) != target:
                if not write:
                    errors.append(f"{location} {path}/{key} 应为 {target}，实际为 {node.get(attr)}")
                elif target is None:
                    del node.attrib[attr]
                else:
                    node.set(attr, target)

    def fail(message):
        if write:
            raise ValueError(message)
        errors.append(message)

    # doc.sections skips section breaks in content controls such as a generated TOC.
    nodes = doc._element.body.xpath("./w:sectPr | .//w:p/w:pPr/w:sectPr")
    sections = [Section(node, doc.part) for node in nodes]
    overrides = {item["index"]: item for item in spec.get("sections", [])}
    if not sections or max(overrides, default=0) > len(sections):
        fail(f"要求的节不存在，当前共 {len(sections)} 节")
    has_settings = any(r.reltype.endswith("/settings") for r in doc.part.rels.values())
    even = has_settings and doc.settings.odd_and_even_pages_header_footer
    # Work backwards so changes in one section cannot leak into a later linked section.
    for index in range(len(sections), 0, -1):
        s = sections[index - 1]
        location = f"第 {index} 节"
        local = overrides.get(index, {})
        page = spec.get("page", {}) | local.get("page", {})
        attrs = {k[:-3]: Cm(v).twips for k, v in page.items()}
        for size, first, last in (("width", "left", "right"), ("height", "top", "bottom")):
            total = attrs.get(size, (getattr(s, "page_" + size) or Cm(0)).twips)
            margins = sum(attrs.get(k, (getattr(s, k + "_margin") or Cm(0)).twips) for k in (first, last))
            if attrs and total and margins >= total:
                fail(f"{location} 页边距过大，版心无可用空间")
            if size in attrs:
                set_attrs(s._sectPr, "pgSz", **{size[0]: attrs.pop(size)})
        if "width_cm" in page and "height_cm" in page:
            set_attrs(s._sectPr, "pgSz", orient="landscape" if page["width_cm"] > page["height_cm"] else "portrait")
        if attrs:
            set_attrs(s._sectPr, "pgMar", **attrs)
        fmt = local.get("page_numbers", spec.get("page_numbers"))
        if fmt:
            set_attrs(s._sectPr, "pgNumType", fmt=fmt)
        if "start" in local:
            set_attrs(s._sectPr, "pgNumType", start=local["start"])
        for key, kind in (("header_text", "header"), ("page_numbers", "footer")):
            value = local.get(key, spec.get(key))
            if value is None:
                continue
            prefixes = [""]
            if even:
                prefixes.append("even_page_")
            if s.different_first_page_header_footer:
                prefixes.append("first_page_")
            for prefix in prefixes:
                name = prefix + kind
                part = getattr(s, name)
                try:
                    p = _margin_content(part, kind == "header", value)
                except ValueError as exc:
                    fail(f"{location} {name} {exc}")
                    continue
                if not write and p is None:
                    fail(f"{location} 缺少 {name}")
                    continue
                if write and (p is None or (kind == "footer" and p.alignment != WD_ALIGN_PARAGRAPH.CENTER)):
                    if index < len(sections) and key not in spec and key not in overrides.get(index + 1, {}):
                        _unlink(getattr(sections[index], name), p)
                    _unlink(part, p)
                    empty = p is None
                    p = part.paragraphs[0]
                    if empty and kind == "header":
                        p.add_run(value)
                    elif empty:
                        _page_field(p, value)
                if kind == "footer":
                    set_attrs(p._p, "pPr/jc", val="center")
    if spec.get("table_style") == "three_line":
        for i, table in enumerate(doc._element.body.iter(_w("tbl")), 1):
            location = f"表 {i}"
            _three_line(table, set_attrs)
    styles = spec.get("styles", {})
    for i, (p, role) in enumerate(iter_roles(doc, spec), 1):
        if role in styles:
            location = f"第 {i} 段 ({role})"
            _paragraph(p._p, styles[role], set_attrs)
    return list(dict.fromkeys(errors))


def apply_layout(doc, spec) -> None:
    _layout(doc, spec, True)


def check_layout(doc, spec) -> list[str]:
    return _layout(doc, spec, False)
