"""Check local font availability and the rendered PDF, without modifying either."""

import os
import re
import shutil
import subprocess
import unicodedata
from collections import Counter
from pathlib import Path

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


def _numbers(text):
    return re.findall(r'[+−-]?[0-9]+(?:[.,][0-9]+)*', unicodedata.normalize('NFKC', text))


def _check_text(doc, spec, rendered, glyphs, actual_numbers):
    errors = []
    expected = Counter()
    numbers = Counter()
    for index, (paragraph, role) in enumerate(iter_roles(doc, spec), 1):
        text = _compact(paragraph.text)
        if not text or paragraph._p.xpath('.//w:instrText|.//w:fldSimple'):
            continue
        style = spec.get('styles', {}).get(role, {})
        expected.update(text)
        numbers.update(_numbers(paragraph.text))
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
    if numbers - actual_numbers:
        errors.append('校样数字与原稿不符，请核对数值、正负号和小数点。')
    return errors


def audit_pdf(pdf: Path, doc, spec: dict) -> tuple[list[str], dict]:
    try:
        import pdfplumber
    except ImportError:
        return ['缺少 pdfplumber，无法核实校样内容和字体。'], {'word_issues': []}
    errors, pdf_only, text = [], [], []
    fonts, unembedded = set(), set()
    glyphs, numbers = Counter(), Counter()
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
            numbers.update(_numbers(page.extract_text()))
            used = {c['fontname'] for c in chars}
            fonts.update(used)
            absent = used - set(_embedded(page.page_obj.resources, set()))
            if absent:
                unembedded.update(absent)
                pdf_only.append(label + '字体未嵌入或无法确认嵌入：' + ', '.join(sorted(absent)))
            for char in chars:
                glyphs.update((_family(char['fontname']), ch) for ch in _compact(char['text']))
            page.close()
    if count:
        errors.extend(_check_text(doc, spec, ''.join(text), glyphs, numbers))
    return errors + pdf_only, {'pages': count, 'fonts': sorted(fonts),
                               'unembedded_fonts': sorted(unembedded), 'word_issues': errors}
