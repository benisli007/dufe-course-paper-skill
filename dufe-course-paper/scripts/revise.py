#!/usr/bin/env python3
"""Replace exact text in selected plain Word paragraphs, preserving other ZIP parts."""
import argparse
import json
from pathlib import Path
from zipfile import ZipFile

from docx.oxml.ns import qn
from lxml import etree as ET

MAIN = 'word/document.xml'


def read(path):
    with ZipFile(path) as z:
        tree = ET.fromstring(z.read(MAIN), parser=ET.XMLParser(resolve_entities=False, no_network=True))
    return tree, tree.find(qn('w:body')).findall(qn('w:p'))


def value(p):
    return ''.join(t.text or '' for t in p.iter(qn('w:t')))


def apply(path, changes, out):
    if out.suffix.lower() != '.docx' or out.exists():
        raise ValueError('须另存为新的 .docx')
    if not isinstance(changes, list) or not changes:
        raise ValueError('提供非空修改数组')
    tree, pars = read(path)
    seen = set()
    for item in changes:
        number, old, new = item['paragraph'], item['old'], item['new']
        if not isinstance(number, int) or not 1 <= number <= len(pars) or number in seen:
            raise ValueError('段号越界或重复，每段限一次：' + str(number))
        seen.add(number)
        p = pars[number-1]
        if not old or not new or not new.strip() or any(c in new for c in '\n\r\t') or value(p).count(old) != 1:
            raise ValueError(f'第{number}段不能唯一匹配、为空或含控制符')
        if any(e.tag not in (qn('w:pPr'), qn('w:r')) for e in p) or p.find('.//' + qn('w:sectPr')) is not None:
            raise ValueError(f'第{number}段含书签、域、分节或复杂结构，请人工局部调整')
        runs = p.findall(qn('w:r'))
        if any(e.tag not in (qn('w:rPr'), qn('w:t')) for r in runs for e in r):
            raise ValueError(f'第{number}段含非纯文字元素，请人工调整')
        nodes = list(p.iter(qn('w:t')))
        start = value(p).index(old)
        end = start + len(old)
        expected = value(p).replace(old, new, 1)
        offset, affected = 0, []
        for t in nodes:
            s = t.text or ''
            if offset < end and offset + len(s) > start:
                affected.append((t, offset, s))
            offset += len(s)
        styles = set()
        for t, _, _ in affected:
            pr = t.getparent().find(qn('w:rPr'))
            styles.add(ET.tostring(pr) if pr is not None else b'')
        if len(styles) != 1:
            raise ValueError(f'第{number}段匹配区跨多种格式，请缩小替换范围')
        for i, (t, pos, s) in enumerate(affected):
            t.text = s[:max(start-pos, 0)] + (new if i == 0 else '') + s[max(end-pos, 0):]
            if t.text and t.text.strip() != t.text:
                t.set(qn('xml:space'), 'preserve')
        if value(p) != expected:
            raise ValueError(f'第{number}段替换结果与预期不符')
    with ZipFile(path) as src, ZipFile(out, 'x') as dst:
        for entry in src.infolist():
            payload = (ET.tostring(tree, encoding='UTF-8', standalone=True, xml_declaration=True)
                       if entry.filename == MAIN else src.read(entry))
            dst.writestr(entry, payload)
    print(f'已另存 {len(seen)} 段修改。分页可能变化，须重新更新目录页码并复核。')


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('docx', type=Path)
    ap.add_argument('--list', action='store_true', help='仅列出表格外的顶层段号和开头')
    ap.add_argument('--changes', type=Path)
    ap.add_argument('--out', type=Path)
    a = ap.parse_args()
    if a.list:
        for i, p in enumerate(read(a.docx)[1], 1):
            if value(p).strip():
                print(i, value(p)[:64])
    elif a.changes and a.out:
        apply(a.docx, json.loads(a.changes.read_text(encoding='utf-8')), a.out)
    else:
        ap.error('选择 --list 或同时提供 --changes、--out')


if __name__ == '__main__':
    main()
