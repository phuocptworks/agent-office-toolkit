"""Hồi quy bookmark và field không có thay đổi văn bản hiển thị."""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing.doc_read import read_docx, W
from editing.compare import compare


class WordMarkupTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def doc(self, name, body, **parts):
        path = self.root / name
        with zipfile.ZipFile(path, 'w') as z:
            z.writestr('word/document.xml', f'<w:document xmlns:w="{W[1:-1]}"><w:body>{body}</w:body></w:document>')
            for part, xml in parts.items():
                z.writestr(part, f'<w:hdr xmlns:w="{W[1:-1]}">{xml}</w:hdr>')
        return path

    def test_read_bookmark_range_and_nested_cross_paragraph_fields(self):
        path = self.doc('a.docx', '''<w:p><w:bookmarkStart w:id="2" w:name="Section"/>
<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText> TO</w:instrText></w:r>
<w:r><w:instrText>C </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>
<w:p><w:fldSimple w:instr=" PAGEREF Section "><w:r><w:t>1</w:t></w:r></w:fldSimple>
<w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkEnd w:id="2"/></w:p>''')
        data = read_docx(path)
        self.assertEqual([b['name'] for b in data['bookmarks']], ['Section', 'Section'])
        self.assertEqual([b['offset'] for b in data['bookmarks']], [0, 1])
        self.assertEqual([f['instruction'] for f in data['fields']], [' TOC ', ' PAGEREF Section '])
        self.assertEqual(data['fields'][0]['end']['paragraph'], 2)
        self.assertTrue(data['fields'][0]['dirty'])

    def test_compare_detects_empty_bookmarks_toc_ref_pageref_and_auxiliary(self):
        plain = self.doc('plain.docx', '<w:p/>')
        cases = ['<w:bookmarkStart w:id="1" w:name="B"/><w:bookmarkEnd w:id="1"/>',
                 '<w:fldSimple w:instr=" REF B "/>', '<w:fldSimple w:instr=" PAGEREF B "/>',
                 '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>']
        for i, markup in enumerate(cases):
            for auxiliary in (False, True):
                with self.subTest(case=i, auxiliary=auxiliary):
                    path = self.doc('rich.docx', '<w:p/>' if auxiliary else f'<w:p>{markup}</w:p>',
                                    **({'word/header1.xml': f'<w:p>{markup}</w:p>'} if auxiliary else {}))
                    result = compare(plain, path)
                    self.assertFalse(result['identical_content'])
                    self.assertTrue(result['differences'])
                    self.assertTrue(compare(path, path)['identical_content'])

    def test_compare_detects_changed_instruction_and_marker_position(self):
        a = self.doc('a.docx', '<w:p><w:bookmarkStart w:id="1" w:name="B"/><w:r><w:t>A</w:t></w:r><w:bookmarkEnd w:id="1"/><w:fldSimple w:instr="REF B"/></w:p>')
        b = self.doc('b.docx', '<w:p><w:r><w:t>A</w:t></w:r><w:bookmarkStart w:id="1" w:name="B"/><w:bookmarkEnd w:id="1"/><w:fldSimple w:instr="PAGEREF B"/></w:p>')
        self.assertFalse(compare(a, b)['identical_content'])
