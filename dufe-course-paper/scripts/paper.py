#!/usr/bin/env python3
"""Compose a new course paper from verified, locally prepared material. No network access."""
import argparse
import json
import re
from copy import deepcopy
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as A, WD_TAB_ALIGNMENT as T, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.shared import Cm, Pt, RGBColor

ASSETS = Path(__file__).resolve().parents[1] / 'assets'
SONG, HEI, FANG, TIMES = '宋体', '黑体', '仿宋', 'Times New Roman'
C, L, R, J = A.CENTER, A.LEFT, A.RIGHT, A.JUSTIFY


def xml(name, /, **attrs):
    node = OxmlElement(name)
    for key, val in attrs.items():
        node.set(qn('w:' + key) if name.startswith('w:') else key, str(val))
    return node


def text(p, value, cn=SONG, size=12, bold=False):
    r = p.add_run(str(value))
    r.font.name, r.font.size, r.bold = TIMES, Pt(size), bold
    r.font.color.rgb = RGBColor(0, 0, 0)
    r._r.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), cn)
    return r


def layout(p, align=J, indent=24, line=22, before=0, after=0, keep=False):
    f = p.paragraph_format
    f.alignment, f.keep_with_next = align, keep
    f.space_before, f.space_after = Pt(before), Pt(after)
    f.left_indent = f.right_indent = Pt(0)
    f.first_line_indent = Pt(indent)
    f.line_spacing = Pt(line) if line > 3 else float(line)
    pr = p._p.get_or_add_pPr()
    if indent:
        pr.find(qn('w:ind')).set(qn('w:firstLineChars'), '200')
    for tag in ('snapToGrid', 'autoSpaceDE', 'autoSpaceDN'):
        pr.append(xml('w:' + tag, val=0))
    return p


def field(p, instruction, cache, size=10.5, cn=SONG):
    r = text(p, '', cn, size)._r
    r.append(xml('w:fldChar', fldCharType='begin', dirty='true'))
    code = xml('w:instrText')
    code.set(qn('xml:space'), 'preserve')
    code.text = ' ' + instruction + ' '
    r.append(code)
    r.append(xml('w:fldChar', fldCharType='separate'))
    result = text(p, cache, cn, size)
    text(p, '', cn, size)._r.append(xml('w:fldChar', fldCharType='end'))
    return result


def bookmark(p, idx, name):
    p._p.insert(1, xml('w:bookmarkStart', id=idx, name=name))
    p._p.append(xml('w:bookmarkEnd', id=idx))


def numeral(n):
    if not 1 <= n < 100:
        raise ValueError('标题数应为 1–99')
    digits = '零一二三四五六七八九'
    a, b = divmod(n, 10)
    return (digits[a] if a > 1 else '') + ('十' if a else '') + (digits[b] if b else '')


def prepare(data):
    for key in ('title', 'abstract', 'keywords', 'body', 'references'):
        if not data.get(key):
            raise ValueError('缺少必需字段：' + key)
    if not 3 <= len(data['keywords']) <= 7 or not isinstance(data['keywords'], list):
        raise ValueError('关键词须为 3–7 项的数组')
    if bool(data.get('abstract_en')) != bool(data.get('keywords_en')):
        raise ValueError('英文摘要与关键词须同时提供或省略')
    if data.get('keywords_en') and len(data['keywords_en']) != len(data['keywords']):
        raise ValueError('请核对中英文关键词是否一一对应')
    refs = data['references']
    by_id = {s['id']: s for s in refs}
    if len(refs) != len(by_id) or len({(s['author'], s['year']) for s in refs}) != len(refs):
        raise ValueError('文献 ID 或著者年份重复；同年文献须用 a、b 区分')
    for s in refs:
        if not all(s.get(k) for k in ('id', 'author', 'year', 'entry', 'locator')):
            raise ValueError('补齐文献 id、author、year、entry、locator')
    used = set()

    def cite(m):
        k = m.group(1)
        if k not in by_id:
            raise ValueError('找不到文献：' + k)
        s = by_id[k]
        used.add(k)
        a, y = s['author'], str(s['year'])
        return f'{a}（{y}）' if m.group(2) else f'（{a}，{y}）'

    index = []
    h1 = h2 = 0
    for b in data['body']:
        if 'h1' in b:
            h1, h2 = h1 + 1, 0
            index.append((numeral(h1) + '、' + b['h1'], 1))
        elif 'h2' in b:
            if not h1:
                raise ValueError('二级标题不能先于一级标题')
            h2 += 1
            index.append(('（' + numeral(h2) + '）' + b['h2'], 2))
        elif 'p' in b:
            b['p'] = re.sub(r'\[\[([\w.-]+)(:n)?\]\]', cite, b['p'])
            if '[[' in b['p']:
                raise ValueError('引文标记残缺')
    if not h1:
        raise ValueError('正文至少要有一级标题')
    if set(by_id) - used:
        raise ValueError('正文未引用：' + ', '.join(sorted(set(by_id) - used)))
    for k, label in [('appendix', '附录'), ('references', '主要参考文献'), ('afterword', '后记')]:
        if data.get(k):
            index.append((label, 1))
    return index


class Paper:
    def __init__(self, data, base):
        self.data, self.base = deepcopy(data), Path(base).resolve()
        self.index = prepare(self.data)
        self.doc = Document(ASSETS / 'assessment.docx')
        self.notes, self.pages = [], []
        self.seq = self.fig = self.tbl = self.eq = 0
        self.doc.core_properties.title = data['title']
        self.doc.settings.odd_and_even_pages_header_footer = True
        self.cover()

    def para(self, value='', cn=SONG, size=12, bold=False, style='Normal', **kw):
        p = layout(self.doc.add_paragraph(style=style), **kw)
        if value:
            text(p, value, cn, size, bold)
        return p

    def title(self, label, size=16, cn=HEI, bold=False, **kw):
        fmt = dict(align=C, indent=0, line=1, before=2*size, after=size, keep=True)
        return self.para(label, cn, size, bold, **(fmt | kw))

    def cover(self):
        # Preserve the converted form and its original logo and comments box.
        root = self.doc._element.body
        i = list(root).index(self.doc.tables[0]._tbl) + 1
        self.back = list(root)[i+1:-1]
        for elem in list(root)[i:-1]:
            root.remove(elem)
        meta = self.data.get('cover', {})
        slots = [(2, 1, 'title', 306), (3, 1, 'name', 135), (3, 3, 'student_id', 99),
                 (4, 1, 'major', 135), (4, 3, 'grade', 99), (5, 1, 'course', 135),
                 (5, 3, 'course_id', 99)]
        for row, col, key, width in slots:
            value = self.data['title'] + self.subtitle if key == 'title' else str(meta.get(key) or '')
            if any(c in value for c in '\n\r\t'):
                raise ValueError('封面字段不能有换行或制表符：' + key)
            if value:
                r = self.doc.paragraphs[row].runs[col]
                size = min(15 if key == 'title' else 14, width / sum(.56 if ord(c)<128 else 1 for c in value))
                r.font.size = Pt(max(10.5, size))
                r.text = '  ' + value + '\t'
                if size < 10.5:
                    print('注意：封面字段可能过长，请渲染复核：' + key)

    @property
    def subtitle(self):
        s = self.data.get('subtitle', '').lstrip('—')
        return '——' + s if s else ''

    def section(self, label, restart=False, even=None):
        sec = self.doc.add_section(WD_SECTION_START.NEW_PAGE)
        p = layout(self.doc.paragraphs[-1], L, 0, 1)
        p.paragraph_format.line_spacing = Pt(1)
        pr = sec._sectPr
        for tag in ('pgNumType', 'docGrid', 'titlePg'):
            for e in pr.findall(qn('w:' + tag)):
                pr.remove(e)
        if restart:
            pr.insert_element_before(xml('w:pgNumType', fmt='decimal', start=1), 'w:cols')
        for h, caption in [(sec.header, label), (sec.even_page_header, even or label)]:
            h.is_linked_to_previous = False
            p = layout(h.paragraphs[0], C, 0, 1)
            if caption:
                text(p, caption, SONG, 10.5, True)
                border = xml('w:pBdr')
                border.append(xml('w:bottom', val='thickThinSmallGap', sz=10, space=3, color='000000'))
                p._p.get_or_add_pPr().insert(1, border)
        for f in (sec.footer, sec.even_page_footer):
            f.is_linked_to_previous = False
            p = layout(f.paragraphs[0], C, 0, 1)
            if label:
                field(p, 'PAGE', '1')

    def front(self):
        d = self.data
        self.section('摘要', True)
        self.title('摘  要')
        for line in d['abstract'].splitlines():
            self.para(line, style='摘要正文')
        p = self.para(align=L, indent=0, before=22)
        text(p, '关键词：', HEI, 14)
        text(p, ' '.join(d['keywords']), HEI)
        if d.get('abstract_en'):
            self.section('ABSTRACT')
            self.title('ABSTRACT', 16, TIMES, True)
            for line in d['abstract_en'].splitlines():
                self.para(line, TIMES, style='摘要正文')
            p = self.para(align=L, indent=0, before=22)
            text(p, 'Key words: ', TIMES, 14, True)
            text(p, '; '.join(d['keywords_en']), TIMES)
        self.section('目录', True)
        self.title('目  录')
        for i, (t, level) in enumerate(self.index, 1):
            p = self.para(style='TOC ' + str(level), align=L, indent=0, line=1.5)
            p.paragraph_format.left_indent = Pt(24 if level == 2 else 0)
            p.paragraph_format.tab_stops.add_tab_stop(Pt(481), T.RIGHT, WD_TAB_LEADER.DOTS)
            link = xml('w:hyperlink', anchor=f'Sec{i}', history=1)
            link.append(text(p, t, FANG)._r)
            p._p.append(link)
            text(p, '\t', FANG)
            self.pages.append(field(p, f'PAGEREF Sec{i} \\h', '?', 12, FANG))

    def heading(self, back=False):
        t, level = self.index[self.seq]
        self.seq += 1
        if back:
            self.section(t)
            if t == '附录':
                p = self.title(t, 14, before=7, after=7)
            elif t == '主要参考文献':
                p = self.title(t, 14, align=L)
            else:
                p = self.title('后  记', 14)
            p._p.get_or_add_pPr().append(xml('w:outlineLvl', val=0))
            if t in ('附录', '主要参考文献') and not self.ended:
                bookmark(p, 9901, 'DUFE_End')
                self.ended = True
        else:
            size, space, face = (14, 14, HEI) if level == 1 else (12, 6, SONG)
            p = self.para(t, face, size, align=L, indent=size*2, line=1,
                          before=space, after=space, keep=True, style=f'Heading {level}')
        bookmark(p, self.seq, f'Sec{self.seq}')

    def table(self, b):
        self.tbl += 1
        data = [b['headers']] + b['rows']
        cols = len(data[0])
        widths = b.get('widths', [1]*cols)
        if not cols or len(widths) != cols or min(widths) <= 0 or any(len(r) != cols for r in data):
            raise ValueError('请核对表头、行长和列宽：' + b['table'])
        p = self.para(f'表{self.tbl}\t' + b['table'] + '\t计量单位：' + b['unit'], HEI, 10.5,
                      True, style='表名', align=L, indent=0, line=1, before=6, after=4, keep=True)
        p.paragraph_format.tab_stops.add_tab_stop(Pt(240), T.CENTER)
        p.paragraph_format.tab_stops.add_tab_stop(Pt(480), T.RIGHT)
        t = self.doc.add_table(rows=len(data), cols=cols)
        t.autofit, t.alignment = False, WD_TABLE_ALIGNMENT.CENTER
        border = xml('w:tblBorders')
        for edge in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
            thick = b.get('accounting') and edge in ('top', 'bottom')
            border.append(xml('w:' + edge, val='nil' if edge in ('left', 'right') else 'single',
                              sz=12 if thick else 4, color='000000'))
        t._tbl.tblPr.append(border)
        sizes = [Pt(480*w/sum(widths)) for w in widths]
        for col, w in zip(t.columns, sizes):
            col.width = w
        for y, (row, vals) in enumerate(zip(t.rows, data)):
            prop = row._tr.get_or_add_trPr()
            prop.append(xml('w:cantSplit'))
            if y == 0:
                prop.append(xml('w:tblHeader'))
            for x, (cell, val) in enumerate(zip(row.cells, vals)):
                cell.width, cell.vertical_alignment = sizes[x], WD_CELL_VERTICAL_ALIGNMENT.CENTER
                p = cell.paragraphs[0]
                p.style = '表内文字'
                numeric = re.fullmatch(r'[+−\-\d.,%％\s]+', str(val))
                layout(p, R if y and numeric else C, 0, 1, 3, 3, len(data) <= 12 or y == 0)
                text(p, val, SONG, 10.5)

    def figure(self, b):
        self.fig += 1
        if 'chart' in b:
            from charts import plot
            image = plot(b['chart'])
        else:
            file = (self.base / b['file']).resolve()
            if not file.is_relative_to(self.base) or file.suffix.lower() not in ('.png', '.jpg', '.jpeg'):
                raise ValueError('图片应放在本项目目录内，使用 PNG 或 JPEG')
            image = str(file)
        p = self.para(align=C, indent=0, line=1, before=5, keep=True)
        shape = text(p, '', size=1).add_picture(image, width=Pt(479))
        if shape.height > Pt(500):
            raise ValueError('图片太高，请拆分或改为横版：' + b['figure'])
        a = shape._inline
        a.tag = qn('wp:anchor')
        for k, v in dict(distT=0, distB=5000, distL=0, distR=0, simplePos=0, relativeHeight=20+self.fig,
                         behindDoc=0, locked=0, layoutInCell=1, allowOverlap=0).items():
            a.set(k, str(v))
        a.insert(0, xml('wp:simplePos', x=0, y=0))
        for i, (axis, rel, tag, val) in enumerate([('H','column','align','center'),
                                                 ('V','paragraph','posOffset','110000')], 1):
            pos = xml('wp:position' + axis, relativeFrom=rel)
            item = xml('wp:' + tag)
            item.text = val
            pos.append(item)
            a.insert(i, pos)
        if a.find(qn('wp:effectExtent')) is None:
            a.insert(4, xml('wp:effectExtent', l=0, t=0, r=0, b=0))
        a.insert(5, xml('wp:wrapTopAndBottom'))
        a.find(qn('wp:docPr')).set('descr', b['figure'])
        p.paragraph_format.line_spacing = Pt(1.6)
        self.para(f'图{self.fig}  ' + b['figure'], HEI, 10.5, style='图名', align=C,
                  indent=0, line=1, before=2, keep=True)

    def equation(self, value):
        self.eq += 1
        p = self.para(style='公式', align=L, indent=21, line=1, before=5.25, after=5.25, keep=True)
        p.paragraph_format.tab_stops.add_tab_stop(Pt(481), T.RIGHT)
        math, run, t = xml('m:oMath'), xml('m:r'), xml('m:t')
        t.text = value
        run.append(deepcopy(text(p, '', SONG, 10.5)._r.rPr))
        run.append(t)
        math.append(run)
        p._p.append(math)
        text(p, f'\t（{self.eq}）式', SONG, 10.5)

    def blocks(self, blocks, appendix=False):
        prev = ''
        for b in blocks:
            types = set(b) & {'h1', 'h2', 'p', 'table', 'figure', 'formula'}
            if len(types) != 1:
                raise ValueError('每个段块仅指定一种类型：' + str(types))
            if 'h1' in b or 'h2' in b:
                if appendix:
                    raise ValueError('附录中用段落或图表，不参与正文标题编号')
                self.heading()
            elif 'p' in b:
                p = self.para(b['p'], indent=0 if b.get('flush') else 24, keep=b.get('keep', False))
                p.paragraph_format.widow_control = True
                if b.get('note'):
                    self.notes.append(b['note'])
                    r = text(p, '', size=10.5)
                    r.font.superscript = True
                    r._r.append(xml('w:footnoteReference', id=len(self.notes)))
            elif 'formula' in b:
                self.doc.paragraphs[-1].paragraph_format.keep_with_next = True
                self.equation(b['formula'])
            else:
                number = f'表{self.tbl+1}' if 'table' in b else f'图{self.fig+1}'
                if not re.search(number + r'(?![0-9])', prev) or not b.get('source'):
                    raise ValueError(number + ' 前一段要点明编号，且图表应有 source')
                self.doc.paragraphs[-1].paragraph_format.keep_with_next = True
                (self.table if 'table' in b else self.figure)(b)
                self.para('资料来源：' + b['source'], SONG, 9, align=L, indent=0,
                          line=1, before=3, after=6, style='图表说明')
            prev = b.get('p', '')

    def add_notes(self):
        if not self.notes:
            return
        settings = self.doc.settings.element
        pr = settings.find(qn('w:footnotePr'))
        if pr is None:
            pr = xml('w:footnotePr')
            settings.append(pr)
        pr.clear()
        pr.extend([xml('w:numFmt', val='decimalEnclosedCircle'), xml('w:numStart', val=1),
                   xml('w:numRestart', val='eachPage')])
        for sec in self.doc.sections:
            sec._sectPr.insert_element_before(deepcopy(pr), 'w:type', 'w:pgSz')
        root = xml('w:footnotes')
        for i, kind in [(-1, 'separator'), (0, 'continuationSeparator')]:
            pr.append(xml('w:footnote', id=i))
            item, p, r = xml('w:footnote', id=i, type=kind), xml('w:p'), xml('w:r')
            r.append(xml('w:' + kind))
            p.append(r)
            item.append(p)
            root.append(item)
        for i, note in enumerate(self.notes, 1):
            item = xml('w:footnote', id=i)
            p = self.para(style='Footnote Text', align=L, indent=0, line=1)
            text(p, '', size=10.5)._r.append(xml('w:footnoteRef'))
            text(p, ' ' + note, size=10.5)
            item.append(p._p)
            root.append(item)
        part = XmlPart(PackURI('/word/footnotes.xml'),
                       'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                       root, self.doc.part.package)
        self.doc.part.relate_to(part, RT.FOOTNOTES)

    def compose(self):
        d = self.data
        self.front()
        course = d.get('cover', {}).get('course', '').strip('《》')
        even = '东北财经大学' + (f'《{course}》' if course else '') + '课程论文'
        self.section(d['title'], True, d.get('even_header') or even)
        p = self.title(d['title'], after=0 if self.subtitle else 16)
        bookmark(p, 9900, 'DUFE_Main')
        self.ended = False
        if self.subtitle:
            self.title(self.subtitle, 15, SONG, before=0)
        self.blocks(d['body'])
        if d.get('appendix'):
            self.heading(True)
            self.blocks(d['appendix'], True)
        self.heading(True)
        refs = sorted(d['references'], key=lambda s: (1, s['entry'].casefold())
                      if s.get('foreign') else (0, ''))
        for i, ref in enumerate(refs, 1):
            p = self.para(f"{i}. {ref['entry']}", style='文献条目', align=L, after=6)
            p.paragraph_format.keep_together = True
        if d.get('afterword'):
            self.heading(True)
            for t in d['afterword'].splitlines():
                self.para(t, '楷体', style='后记文字')
        if d.get('include_rubric'):
            self.section('')
            for el in self.back:
                self.doc._element.body.insert(-1, el)
        self.add_notes()
        assert self.seq == len(self.index)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('input', type=Path)
    ap.add_argument('output', type=Path)
    ap.add_argument('--render', action='store_true', help='预排、回填目录页码并输出最终 PDF')
    args = ap.parse_args()
    out = args.output.resolve()
    if out.suffix.lower() != '.docx' or out.exists() or (args.render and out.with_suffix('.pdf').exists()):
        ap.error('请指定新的 .docx 文件；不会覆盖已有 Word 或 PDF')
    data = json.loads(args.input.read_text(encoding='utf-8'))
    paper = Paper(data, args.input.resolve().parent)
    paper.compose()
    out.parent.mkdir(parents=True, exist_ok=True)
    if args.render:
        from review import render_with_pages
        render_with_pages(paper, out)
    else:
        paper.doc.save(out)
        print('尚未渲染，目录缓存为 ?。交付前须在 Word 中更新全部域、核实页码。')
    print(out)


if __name__ == '__main__':
    main()
