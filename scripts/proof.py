"""Check local font availability and the rendered PDF, without modifying either."""

import os
import re
import shutil
import subprocess
import unicodedata
from collections import Counter
from pathlib import Path

from docx.oxml.ns import qn

from layout import iter_roles


_ALIASES = {
    '宋体': 'simsun', '新宋体': 'nsimsun', '黑体': 'simhei', '仿宋': 'fangsong',
    '楷体': 'kaiti', '微软雅黑': 'microsoftyahei', '微软雅黑ui': 'microsoftyaheiui',
    '华文宋体': 'stsong', '华文仿宋': 'stfangsong', '华文楷体': 'stkaiti',
    '华文细黑': 'stxihei', '华文中宋': 'stzhongsong', '等线': 'dengxian',
    '思源黑体cn': 'sourcehansanscn', '思源宋体cn': 'sourcehanserifcn',
}


def _key(name):
    name = re.sub(r'[\s_-]', '', name.casefold())
    return _ALIASES.get(name, name)


def _family(name):
    name = re.sub(r'^[A-Z]{6}\+|-(?:Roman|\d+)$', '', name)
    key = re.sub(r'(?:bolditalic|bold|italic|regular)(?:mt)?$', '', _key(name))
    return {'timesnewromanpsmt': 'timesnewroman', 'timesnewromanps': 'timesnewroman',
            'arialmt': 'arial'}.get(key, key)


def _installed():
    if os.name == 'nt':
        import winreg
        for hive, directory in [(winreg.HKEY_LOCAL_MACHINE, Path(os.environ['WINDIR']) / 'Fonts'),
                                (winreg.HKEY_CURRENT_USER, Path(os.environ['LOCALAPPDATA']) / 'Microsoft/Windows/Fonts')]:
            try:
                key = winreg.OpenKey(hive, r'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts')
            except FileNotFoundError:
                continue
            with key:
                for index in range(winreg.QueryInfoKey(key)[1]):
                    name, filename, _ = winreg.EnumValue(key, index)
                    if isinstance(filename, str) and (directory / os.path.expandvars(filename)).is_file():
                        yield from name.split(' (')[0].split(' & ')
    elif shutil.which('fc-list'):
        result = subprocess.run(['fc-list', '--format=%{family}\n'], check=True,
                                stdout=subprocess.PIPE, encoding='utf-8', timeout=30)
        for line in result.stdout.splitlines():
            yield from line.split(',')
    else:
        raise ValueError('无法核验已装字体，请提供可用的 fc-list 或 Windows 字体注册表。')


def missing_fonts(names: list[str]) -> list[str]:
    if not names:
        return []
    installed = {_key(name) for name in _installed()}
    return sorted({name for name in names if _key(name) not in installed})


def _embedded(resources, seen):
    from pdfminer.pdftypes import resolve1
    resources = resolve1(resources)
    if id(resources) in seen:
        return
    seen.add(id(resources))
    for ref in resolve1(resources.get('Font', {})).values():
        font = resolve1(ref)
        for child in resolve1(font.get('DescendantFonts', [font])):
            child = resolve1(child)
            desc = resolve1(child.get('FontDescriptor', {}))
            if any(resolve1(desc.get(key)) for key in ('FontFile', 'FontFile2', 'FontFile3')):
                for name in (font.get('BaseFont'), child.get('BaseFont'), desc.get('FontName')):
                    if name:
                        yield name.name
    for ref in resolve1(resources.get('XObject', {})).values():
        obj = resolve1(ref)
        if 'Resources' in obj:
            yield from _embedded(obj['Resources'], seen)


def _compact(text):
    return ''.join(unicodedata.normalize('NFKC', text).split())


_NUMBER = re.compile(r'[+−-]?[0-9]+(?:[.,][0-9]+)*')


def _static_parts(paragraph, depth):
    """A complex field can span runs or paragraphs. Never concatenate numbers across a field."""
    p = paragraph._p
    if not depth and not p.xpath('.//w:fldChar | .//w:fldSimple'):
        return [paragraph.text], 0
    parts = [[]]
    for node in p.xpath('./w:r/* | ./w:hyperlink/w:r/* | ./w:fldSimple | ./w:hyperlink/w:fldSimple'):
        if node.tag == qn('w:fldChar'):
            kind = node.get(qn('w:fldCharType'))
            if kind == 'begin':
                depth += 1
            elif kind == 'end' and depth:
                depth -= 1
                if not depth:
                    parts.append([])
        elif not depth:
            if node.tag == qn('w:fldSimple'):
                parts.append([])
            elif node.tag == qn('w:t'):
                parts[-1].append(node.text or '')
            elif node.tag in (qn('w:tab'), qn('w:br'), qn('w:cr')):
                parts[-1].append(' ')
    return [''.join(part) for part in parts], depth


def _check_order(blocks, extracted):
    # Keep number boundaries after removing layout whitespace, e.g. cells "1 23" vs "12 3".
    def marked(text):
        return _compact(_NUMBER.sub(lambda m: '\0' + m[0] + '\0', text))

    def labels(text):
        return _compact(_NUMBER.sub('\0', text))

    stream = marked(extracted)
    cursor = 0
    for index, part in blocks:
        fragment = marked(part)
        offset = stream.find(fragment, cursor)
        if offset < 0:
            source = ' '.join(text for _, text in blocks)
            # Consume matches in order while tolerating extra numbers such as page folios.
            actual = iter(_NUMBER.findall(extracted))
            if any(n not in actual for n in _NUMBER.findall(source)) and labels(source) in labels(extracted):
                return [f'第 {index} 段附近的数字与正文或表格位置不符，请核对数值顺序。'], None
            return [], f'从第 {index} 段起无法按顺序对应校样，请逐段核对正文、表格单元格和数字。'
        cursor = offset + len(fragment)
    return [], None


def _check_text(doc, spec, rendered, glyphs, extracted):
    errors = []
    expected = Counter()
    numbers = Counter()
    beside_field = Counter()
    blocks = []
    depths = Counter()
    last_row = None
    for index, (paragraph, role) in enumerate(iter_roles(doc, spec), 1):
        root = paragraph._p.getroottree().getroot()
        parts, depths[root] = _static_parts(paragraph, depths[root])
        row = next(paragraph._p.iterancestors(qn('w:tr')), None) if len(parts) == 1 else None
        parts = [unicodedata.normalize('NFKC', part) for part in parts]
        for i, part in enumerate(parts):
            for match in _NUMBER.finditer(part):
                numbers[match[0]] += 1
                if ((i and match.start() == 0) or
                        (match.end() == len(part) and (i + 1 < len(parts) or depths[root]))):
                    beside_field[match[0]] += 1
        parts = [part for part in parts if part.strip()]
        if not parts:
            last_row = None
            continue
        if role not in ('header', 'footer'):
            if row is not None and row is last_row:
                first, cells = blocks[-1]
                blocks[-1] = first, cells + ' ' + parts[0]
            else:
                blocks.extend((index, part) for part in parts)
            last_row = row
        raw = ' '.join(parts)
        text = _compact(raw)
        style = spec.get('styles', {}).get(role, {})
        expected.update(text)
        mismatches = set()
        for char in text:
            if not char.isalnum():
                continue
            name = style.get('east_asia' if unicodedata.east_asian_width(char) in 'WF' else 'latin')
            if name:
                key = (_key(name), char)
                glyphs[key] -= 1
                if glyphs[key] < 0:
                    mismatches.add(name)
        if mismatches:
            errors.append(f'第 {index} 段（{role}）未核实指定字体或存在替代：{", ".join(sorted(mismatches))}')
    missing = expected - Counter(rendered)
    if missing:
        errors.append(f'校样文本缺少 {missing.total()} 个字符，请逐页比对原稿。')
    absent = numbers - Counter(_NUMBER.findall(extracted))
    # A SEQ field can turn a static prefix "2026" into the single PDF token "2026001".
    if absent and (not absent <= beside_field or any(n not in extracted for n in absent)):
        errors.append('校样数字与原稿不符，请核对数值、正负号和小数点。')
    if errors:
        return errors, None
    if any(depths.values()):
        return [], '文稿含未闭合的域，请核对域范围及后续正文、页眉和页脚。'
    if absent:
        return [], '数字可能与相邻的域结果连写，请逐项核对域前后的数值。'
    return _check_order(blocks, extracted)


def audit_pdf(pdf: Path, doc, spec: dict) -> tuple[list[str], dict]:
    try:
        import pdfplumber
    except ImportError:
        return ['缺少 pdfplumber，无法核实校样内容和字体。'], {'word_issues': []}
    errors, pdf_only, text = [], [], []
    fonts, unembedded = set(), set()
    glyphs, lines = Counter(), []
    with pdfplumber.open(pdf) as proof:
        count = len(proof.pages)
        if not count:
            pdf_only.append('校样没有页面。')
        for page in proof.pages:
            label = f'第 {page.page_number} 页'
            chars = [c for c in page.chars if c['text'].strip()]
            if not chars and not page.images:
                errors.append(label + '疑似空白，请核对是否为规定的留白页。')
            left, top, right, bottom = page.cropbox or page.bbox
            if any(c['x0'] < left - 1 or c['x1'] > right + 1 or c['top'] < top - 1
                   or c['bottom'] > bottom + 1 for c in chars + page.images):
                errors.append(label + '文字或图片越界。')
            content = _compact(''.join(c['text'] for c in chars))
            if re.search(r'[\x00\ufffd]|\(cid:\d+\)', content):
                errors.append(label + '存在缺字或无法解码的字形。')
            text.append(content)
            lines.append(page.extract_text())
            used = {c['fontname'] for c in chars}
            fonts.update(used)
            absent = used - set(_embedded(page.page_obj.resources, set()))
            if absent:
                unembedded.update(absent)
                pdf_only.append(label + '字体未嵌入或无法确认嵌入：' + ', '.join(sorted(absent)))
            for char in chars:
                glyphs.update((_family(char['fontname']), ch) for ch in _compact(char['text']))
            page.close()
    evidence = {'pages': count, 'fonts': sorted(fonts),
                'unembedded_fonts': sorted(unembedded), 'word_issues': errors}
    if count:
        issues, review = _check_text(doc, spec, ''.join(text), glyphs, unicodedata.normalize('NFKC', '\n'.join(lines)))
        errors.extend(issues)
        if review:
            evidence['review'] = review
    return errors + pdf_only, evidence
