#!/usr/bin/env python3
"""Read-only counts, layout checks and optional page previews for DUFE papers."""
import argparse
import json
import re
import os
import sys
import shutil
import subprocess
import tempfile
from pathlib import Path
from zipfile import ZipFile

from paths import office_path
from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET


def office_env(folder):
    # Some macOS LibreOffice builds cannot discover on-demand Chinese fonts.
    # Limit fallbacks and the cache to the temporary render, never change the OS.
    env = os.environ.copy()
    if sys.platform != 'darwin' or env.get('FONTCONFIG_FILE'):
        return env
    fc = ET.Element('fontconfig')
    fonts = folder / 'fonts'
    fonts.mkdir(exist_ok=True)
    for file in Path('/System/Library/AssetsV2').glob('com_apple_MobileAsset_Font*/*.asset/AssetData/*'):
        if file.name.lower() in ('kaiti.ttc', 'stfangso.ttf', 'stheiti.ttf', 'simsong.ttc'):
            link = fonts / file.name
            if file.is_file() and not link.exists():
                link.symlink_to(file)
    for d in (Path('/System/Library/Fonts/Supplemental'), fonts, Path('/Library/Fonts'), Path.home()/'Library/Fonts'):
        if d.is_dir():
            ET.SubElement(fc, 'dir').text = str(d)
    ET.SubElement(fc, 'cachedir').text = str(folder / 'fontcache')
    for cn, en, alt in [('宋体','SimSun','Songti SC'), ('黑体','SimHei','STHeiti'),
                        ('仿宋','FangSong','STFangsong'), ('楷体','KaiTi','Kaiti SC')]:
        for name in (cn, en):
            group = ET.SubElement(fc, 'alias', binding='strong')
            ET.SubElement(group, 'family').text = name
            ET.SubElement(ET.SubElement(group, 'accept'), 'family').text = alt
    conf = folder / 'fonts.conf'
    ET.ElementTree(fc).write(str(conf), encoding='UTF-8', xml_declaration=True)
    env['FONTCONFIG_FILE'] = str(conf)
    return env


def convert(files, folder, fmt):
    office = office_path()
    if not office:
        raise RuntimeError('未找到 LibreOffice；可指定 DUFE_SOFFICE 或在 Word 内手动更新域并导出 PDF。')
    args = [office, '-env:UserInstallation=' + (folder / 'lo').as_uri(), '--headless',
            '--convert-to', fmt, '--outdir', str(folder), *map(str, files)]
    subprocess.run(args, check=True, timeout=180, capture_output=True, env=office_env(folder))
    paths = [folder / (f.stem + '.' + fmt.split(':')[0]) for f in files]
    if not all(p.exists() for p in paths):
        raise RuntimeError('未生成转换文件，请检查 Office、文件格式及字体。')
    return paths


def clean(value):
    return re.sub(r'\s', '', value)


def render_with_pages(paper, out):
    """Use actual PDF destinations, not guessed physical page offsets, for Word caches."""
    import pymupdf
    with tempfile.TemporaryDirectory() as t:
        base = Path(t).resolve()
        for iteration in range(3):
            tmp = base / f'pass{iteration}.docx'
            paper.doc.save(tmp)
            pdf = convert([tmp], base, 'pdf')[0]
            with pymupdf.open(pdf) as doc:
                toc = doc.get_toc()
                if [clean(row[1]) for row in toc] != [clean(s) for s, _ in paper.index]:
                    raise RuntimeError('PDF 书签与标题不一致，请用 Word 更新域并人工核页。')
                nums = []
                for _, label, num in toc:
                    page = doc[num-1]
                    footer = [b[4].strip() for b in page.get_text('blocks')
                              if b[1] > page.rect.height-54 and b[4].strip().isdigit()]
                    if len(footer) != 1:
                        raise RuntimeError('无法唯一识别页码：' + label)
                    nums.append(footer[0])
            if nums == [r.text for r in paper.pages]:
                shutil.copyfile(tmp, out)
                shutil.copyfile(pdf, out.with_suffix('.pdf'))
                return
            for r, n in zip(paper.pages, nums):
                r.text = n
        raise RuntimeError('目录未稳定，请人工检查分页。')


def count(value):
    return {'纯汉字': len(re.findall(r'[\u3400-\u9fff]', value)), '非空白字符': len(clean(value)),
            '估算字数': len(re.findall(r'[\u3400-\u9fff]|[a-zA-Z]+(?:[-’\'][a-zA-Z]+)*|\d+(?:[.,]\d+)*', value))}


def inspect(path):
    doc = Document(path)
    with ZipFile(path) as z:
        notes = ET.fromstring(z.read('word/footnotes.xml')) if 'word/footnotes.xml' in z.namelist() else None
    root = doc._element.body
    report, flags = {}, []
    paragraphs = list(root.iter(qn('w:p')))
    def string(p):
        return ''.join(e.text or '' for e in p.iter() if e.tag in {qn('w:t'), qn('m:t')})
    texts = list(map(string, paragraphs))
    full = '\n'.join(texts)
    if notes is not None:
        full += '\n' + string(notes)
    report['全稿（含封面、目录、表格、脚注等，不含页眉页脚与图片内文字）'] = count(full)
    p_list = doc.paragraphs
    marks = {m.get(qn('w:name')): i for i, p in enumerate(p_list)
             for m in p._p.findall(qn('w:bookmarkStart'))}
    start, end = marks.get('DUFE_Main'), marks.get('DUFE_End')
    prose = []
    if start is not None and end is not None and start < end:
        for i in range(start+1, end):
            p = p_list[i]
            if i == start+1 and p.text.startswith('——') and p.style.name == 'Normal':
                continue
            if p.style.name == 'Normal' and p.text.strip():
                prose.append(p.text)
                sp = p._p.find('./' + qn('w:pPr') + '/' + qn('w:spacing'))
                ind = p._p.find('./' + qn('w:pPr') + '/' + qn('w:ind'))
                if sp is None or sp.get(qn('w:line')) != '440' or sp.get(qn('w:lineRule')) != 'exact':
                    flags.append('正文段落非固定 22 磅')
                if (ind is None or ind.get(qn('w:firstLineChars')) != '200') and p_list[i-1].style.name != '公式':
                    flags.append('有正文段落顶格或未缩进两字符，核对是否为公式说明')
                for r in p.runs:
                    if not r.text:
                        continue
                    fonts = r._r.find('./' + qn('w:rPr') + '/' + qn('w:rFonts'))
                    if (fonts is None or fonts.get(qn('w:eastAsia')) != '宋体' or
                            r.font.name != 'Times New Roman' or not r.font.size or r.font.size.pt != 12):
                        flags.append('正文直接字体非小四宋体/Times New Roman，检查是否有特殊字符')
        report['正文纯段落（不含题名、各级标题、表格、图注、公式及脚注）'] = count('\n'.join(prose))
    else:
        flags.append('未找到正文边界书签；请人工界定正文，不以全稿代替')
    abstract = ''.join(p.text for p in p_list if p.style.name == '摘要正文' and re.search('[一-龥]', p.text))
    if abstract:
        report['中文摘要'] = count(abstract)
        if not 300 <= count(abstract)['估算字数'] <= 500:
            flags.append('中文摘要估算字数不在 300–500，按实际统计复核')
    else:
        flags.append('未识别摘要样式，请人工核对')
    if '东北财经大学本科生论文形式课程考试成绩评定单' not in clean(full[:155]):
        flags.append('未识别指定评定单标题')
    elif len(p_list) >= 6:
        fields = [(3,1,'姓名'), (3,3,'学号'), (4,1,'专业'), (4,3,'年级'), (5,1,'课程'), (5,3,'课号')]
        report['封面留空（按需补）'] = [k for i,j,k in fields if len(p_list[i].runs)<=j or not p_list[i].runs[j].text.strip()]
    for i, sec in enumerate(doc.sections, 1):
        vals = [sec.page_width, sec.page_height, sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin]
        if any(x is None or abs(x.mm-y) > .15 for x, y in zip(vals, (210,297,20,20,20,20))):
            flags.append(f'第{i}节纸张或页边距不是 A4 四边 2 cm')
    links = [e.get(qn('w:anchor')) for e in root.iter(qn('w:hyperlink')) if e.get(qn('w:anchor'))]
    if any(t not in marks for t in links):
        flags.append('存在目标书签缺失的内部链接')
    if any('?' in p.text for p in p_list if p.style.name.startswith('TOC ')):
        flags.append('目录页码尚未回填')
    if any(x in full for x in ['[[', '待补', '待核', '虚构算例', '排版演示', '错误!未定义', 'Error! Reference']):
        flags.append('存在测试、待核标记或失效域，不可直接交稿')
    for style, kind in [('表名', '表'), ('图名', '图')]:
        names = [p.text for p in p_list if p.style.name == style]
        report[kind + '题数量'] = len(names)
        if any(not re.match(kind + str(i) + r'(?!\d)', n) for i,n in enumerate(names, 1)):
            flags.append(kind + '题编号不连续')
    report['分节数'] = len(doc.sections)
    report['文献条目数'] = sum(p.style.name == '文献条目' for p in p_list)
    report['需关注'] = list(dict.fromkeys(flags))
    return report, prose


def office_counts(path, prose, base):
    folder = base / 'stats'
    folder.mkdir()
    whole = folder / 'whole.docx'
    shutil.copyfile(path, whole)
    files = [whole]
    if prose:
        body = Document()
        for line in prose:
            body.add_paragraph(line)
        body.save(folder / 'prose.docx')
        files.append(folder / 'prose.docx')
    result = {}
    for f, label in zip(convert(files, folder, 'odt'), ['全稿', '正文纯段落']):
        with ZipFile(f) as z:
            meta = ET.fromstring(z.read('meta.xml'))
        n = meta.xpath('//*[local-name()="document-statistic"]/@*[local-name()="word-count"]')
        if n:
            result[label] = int(n[0])
    return result


def previews(pdf, folder, report):
    import pymupdf
    with pymupdf.open(pdf) as doc:
        report['PDF页数'] = len(doc)
        fonts = sorted({f[3].split('+')[-1] for page in doc for f in page.get_fonts()})
        report['PDF字体（检查替代情况）'] = fonts
        if not any(re.search('song|simsun|宋体', font, re.I) for font in fonts):
            report['需关注'].append('未识别宋体类 PDF 字体，检查中文是否替换或缺字')
        for i, page in enumerate(doc, 1):
            page.get_pixmap(matrix=pymupdf.Matrix(1.55, 1.55)).save(folder / f'{i:03}.png')
            blocks = [b for b in page.get_text('blocks') if 49 < b[1] < page.rect.height-54]
            if not blocks and not page.get_images():
                report['需关注'].append(f'第{i}页疑似空白')
            if i == 1 and '任课教师签字' not in clean(page.get_text()):
                report['需关注'].append('封面可能溢出，检查签字栏')
            if i == 2 and '摘要' not in clean(page.get_text()):
                report['需关注'].append('第 2 页未识别中文摘要')
            if re.search(r'Error!|错误[！!]|Reference source not found', page.get_text()):
                report['需关注'].append(f'第{i}页疑似域错误')


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('docx', type=Path)
    ap.add_argument('--preview', type=Path, help='新建目录输出每页 PNG 和检查结果')
    ap.add_argument('--pdf', type=Path, help='复用同版 PDF，须同时指定 --preview')
    ap.add_argument('--office-count', action='store_true', help='附加 LibreOffice 统计')
    ap.add_argument('--scope', choices=['body', 'full'], default='body', help='字数范围：正文纯段落或全稿')
    ap.add_argument('--target', type=int, nargs=2, metavar=('MIN', 'MAX'), help='目标字数区间')
    a = ap.parse_args()
    if a.target and not 0 <= a.target[0] <= a.target[1]:
        ap.error('目标字数范围错误')
    if a.pdf and not a.preview:
        ap.error('--pdf 与 --preview 一起用')
    report, prose = inspect(a.docx)
    with tempfile.TemporaryDirectory() as t:
        base = Path(t).resolve()
        if a.office_count:
            report['LibreOffice 词数（不等于 Word 实测）'] = office_counts(a.docx, prose, base)
        if a.preview:
            pdf = a.pdf or convert([a.docx.resolve()], base, 'pdf')[0]
            a.preview.mkdir(parents=True, exist_ok=False)
            previews(pdf, a.preview, report)
    if a.target:
        label = '全稿' if a.scope == 'full' else '正文纯段落'
        mode = 'LibreOffice 词数' if a.office_count else '估算字数'
        if a.office_count:
            value = report['LibreOffice 词数（不等于 Word 实测）'].get(label)
        else:
            value = next((v['估算字数'] for k,v in report.items() if k.startswith(label)), None)
        report['目标范围'] = {'范围': label, '口径': mode, '区间': a.target, '实际': value}
        if value is None:
            report['需关注'].append('无法按目标口径统计；需人工核对')
        elif not a.target[0] <= value <= a.target[1]:
            report['需关注'].append(f'{label}按{mode}为 {value}，不在指定范围内')
    result = json.dumps(report, ensure_ascii=False, indent=2)
    print(result)
    if a.preview:
        (a.preview / 'review.json').write_text(result, encoding='utf-8')


if __name__ == '__main__':
    main()
