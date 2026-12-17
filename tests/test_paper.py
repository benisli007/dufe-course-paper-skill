"""Offline regression checks. Run: python -m unittest discover -s tests"""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1] / 'dufe-course-paper'
sys.path.insert(0, str(ROOT / 'scripts'))
from paper import Paper, prepare
from review import inspect
from revise import apply, read, value


class PaperTest(unittest.TestCase):
    def setUp(self):
        self.data = json.loads((ROOT/'assets'/'example.json').read_text(encoding='utf-8'))
        # Exercise local bitmap input without requiring system fonts or LibreOffice.
        self.dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.dir.cleanup)
        self.base = Path(self.dir.name)
        from PIL import Image
        Image.new('RGB', (600, 180), 'white').save(self.base/'fixture.png')
        self.figure = next(b for b in self.data['body'] if 'figure' in b)
        self.figure.pop('chart')
        self.figure['file'] = 'fixture.png'

    def build(self):
        paper = Paper(self.data, self.base)
        paper.compose()
        out = self.base/'result.docx'
        paper.doc.save(out)
        return out

    def test_document_structure_and_count_scope(self):
        path = self.build()
        doc = Document(path)
        self.assertEqual(len(doc.sections), 9)
        self.assertEqual(len(doc.tables), 3)
        self.assertEqual([i for i, s in enumerate(doc.sections) if s._sectPr.xpath('./w:pgNumType[@w:start="1"]')], [1, 3, 4])
        self.assertNotIn('PAGE', doc.sections[0].footer._element.xml)
        self.assertEqual(len(doc._element.body.xpath('.//w:footnoteReference')), 1)
        with ZipFile(path) as z:
            self.assertIn(b'eachPage', z.read('word/settings.xml'))
            self.assertIn(b'decimalEnclosedCircle', z.read('word/settings.xml'))
            self.assertIn('第1页', z.read('word/footnotes.xml').decode())
        report, prose = inspect(path)
        self.assertEqual(report['表题数量'], 1)
        self.assertEqual(report['图题数量'], 1)
        self.assertEqual(len(prose), sum('p' in b for b in self.data['body']))
        self.assertIn('虚构算例（2000）', prose[0])
        self.assertNotIn(self.data['subtitle'], ''.join(prose))
        self.assertNotIn(self.data['appendix'][0]['p'], ''.join(prose))

    def test_short_course_version(self):
        for key in ('abstract_en', 'keywords_en', 'appendix', 'afterword', 'include_rubric', 'subtitle'):
            del self.data[key]
        self.data['cover']['course_id'] = '0000'
        self.data['body'].insert(1, {'h2': '测量口径'})
        d = Document(self.build())
        self.assertEqual(len(d.sections), 5)
        self.assertEqual(len(d.tables), 2)
        self.assertIn('0000', d.paragraphs[5].text)
        self.assertIn('（一）测量口径', [p.text for p in d.paragraphs])
        self.assertNotIn('ABSTRACT', [p.text for p in d.paragraphs])

    def test_missing_and_unused_references(self):
        self.data['body'][1]['p'] = '[[missing]]'
        with self.assertRaisesRegex(ValueError, '找不到文献'):
            prepare(self.data)
        self.data['body'][1]['p'] = '未标引'
        with self.assertRaisesRegex(ValueError, '正文未引用'):
            prepare(self.data)

    def test_scoped_edit_preserves_non_document_parts(self):
        path = self.build()
        out = self.base/'new.docx'
        strings = [value(p) for p in read(path)[1]]
        def edit(target, replacement):
            number = next(i for i, s in enumerate(strings, 1) if target in s)
            apply(path, [dict(paragraph=number, old=target, new=replacement)], out)
        with self.assertRaisesRegex(ValueError, '非纯文字'):
            edit('同一组业务', '一组业务')  # native footnote
        edit('两批的排序反转', '两批排名互换')
        self.assertEqual([value(p) for p in read(out)[1]],
                         [v.replace('两批的排序反转', '两批排名互换') for v in strings])
        with ZipFile(path) as old, ZipFile(out) as new:
            self.assertEqual(old.namelist(), new.namelist())
            for key in old.namelist():
                if key != 'word/document.xml':
                    self.assertEqual(old.read(key), new.read(key))
        with self.assertRaisesRegex(ValueError, '另存'):
            edit('两批的排序反转', '改变')

    def test_invalid_exhibits(self):
        self.figure['source'] = ''
        with self.assertRaisesRegex(ValueError, 'source'):
            self.build()
        self.figure.update(source='测试', file='../not-in-project.png')
        with self.assertRaisesRegex(ValueError, '项目目录'):
            self.build()


if __name__ == '__main__':
    unittest.main()
