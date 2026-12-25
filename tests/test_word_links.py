"""Đọc lại độc lập các op Word mới, nhiều run, tracked changes và ca từ chối."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from docx import Document
from docx.oxml import parse_xml
from lxml import etree as E
from editing import word
from editing.compare import compare
from editing.doc_read import read_docx, W, R


class WordLinksTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory(prefix='word-links-')
        cls.addClassCleanup(cls.tmp.cleanup)
        cls.root = Path(cls.tmp.name)
        cls.base = cls.root/'base.docx'
        subprocess.run([sys.executable, '-P', str(ROOT/'office.py'), 'create', '--format', 'docx',
                        '--input', str(ROOT/'native/examples/brief.docx.json'), '--output', str(cls.base)],
                       check=True, capture_output=True)

    def setUp(self):
        self.source = self.root/(self._testMethodName+'-in.docx')
        self.out = self.root/(self._testMethodName+'-out.docx')
        doc = Document(self.base)
        p = doc.paragraphs[0]
        p.clear()
        p.add_run('Đầu liên ').bold = True
        p.add_run('kết cuối').italic = True
        doc.save(self.source)

    def edit(self, ops, source=None):
        spec = {'schema_version': 1, 'operations': ops}
        word.edit(source or self.source, self.out, spec)
        self.assertTrue(word.verify(source or self.source, self.out, spec)['valid'])
        return Document(self.out)

    def xml(self, name='word/document.xml', path=None):
        with ZipFile(path or self.out) as z:
            return E.fromstring(z.read(name))

    def link(self, **fields):
        return {'op': 'hyperlink', 'target': {'paragraph': 1}, 'find': 'liên kết', **fields}

    def test_cross_runs_preserves_formatting_and_reader(self):
        self.edit([self.link(url='https://example.com/path?q=1#x')])
        p = self.xml().find('.//'+W+'body/'+W+'p')
        self.assertEqual(''.join(p.itertext()), 'Đầu liên kết cuối')
        links = p.findall(W+'hyperlink')
        self.assertEqual([''.join(x.itertext()) for x in links], ['liên ', 'kết'])
        self.assertIsNotNone(links[0].find('.//'+W+'b'))
        self.assertIsNotNone(links[1].find('.//'+W+'i'))
        self.assertEqual([r.text for r in Document(self.out).paragraphs[0].runs], ['Đầu ', ' cuối'])
        rels = {r.get('Id'): r.get('Target') for r in self.xml('word/_rels/document.xml.rels')}
        self.assertEqual({rels[x.get(R+'id')] for x in links}, {'https://example.com/path?q=1#x'})
        result = read_docx(self.out, {'styles': True})['blocks'][0]
        self.assertEqual(''.join(r['text'] for r in result['runs'] if r.get('link')), 'liên kết')
        self.assertFalse(compare(self.source, self.out)['identical_content'])

    def test_update_remove_keep_styles(self):
        self.edit([self.link(url='https://example.com'), self.link(action='update', url='mailto:a@example.com')])
        runs = read_docx(self.out, {'styles': True})['blocks'][0]['runs']
        self.assertEqual({r['link'] for r in runs if 'link' in r}, {'mailto:a@example.com'})
        p = self.edit([self.link(url='http://example.com'), self.link(action='remove')]).paragraphs[0]
        self.assertEqual(p.text, 'Đầu liên kết cuối')
        self.assertFalse(p._p.xpath('./w:hyperlink'))
        self.assertEqual([(r.text, r.bold, r.italic) for r in p.runs],
                         [('Đầu ', True, None), ('liên ', True, None), ('kết', None, True), (' cuối', None, True)])
        self.assertTrue(compare(self.source, self.out)['identical_content'])

    def test_bookmark_rename_remove_and_anchor(self):
        self.edit([{'op': 'bookmark', 'name': 'Section_1', 'target': {'paragraph': 1}}, self.link(bookmark='Section_1'),
                   {'op': 'bookmark', 'action': 'rename', 'name': 'Section_1', 'new_name': 'Section_2'}])
        root = self.xml()
        start, end = root.find('.//'+W+'bookmarkStart'), root.find('.//'+W+'bookmarkEnd')
        self.assertEqual(start.get(W+'id'), end.get(W+'id'))
        self.assertEqual(start.get(W+'name'), 'Section_2')
        self.assertTrue(all(x.get(W+'anchor') == 'Section_2' for x in root.iter(W+'hyperlink')))
        self.edit([{'op': 'bookmark', 'action': 'remove', 'name': 'Section_2'}], self.out)
        self.assertIsNone(self.xml().find('.//'+W+'bookmarkStart'))
        self.assertEqual(read_docx(self.out)['blocks'][0]['text'], 'Đầu liên kết cuối')

    def test_header_links_and_unique_bookmark(self):
        doc = Document(self.source)
        doc.sections[0].header.paragraphs[0].text = 'Header'
        doc.save(self.source)
        target = {'scope': 'header', 'paragraph': 1}
        self.edit([{'op': 'bookmark', 'name': 'HeaderMark', 'target': target},
                   {'op': 'hyperlink', 'target': target, 'find': 'Header', 'url': 'https://header.test'}])
        self.assertEqual(read_docx(self.out, {'styles': True})['headers'][0]['runs'][0]['link'], 'https://header.test')
        self.assertFalse(compare(self.source, self.out)['identical_content'])
        with self.assertRaisesRegex(ValueError, 'already exists'):
            self.edit([{'op': 'bookmark', 'name': 'headermark', 'target': {'paragraph': 1}}], self.out)

    def test_tracked_changes_and_other_parts_preserved(self):
        doc = Document(self.source)
        p = doc.paragraphs[0]
        p.clear()
        p._p.append(parse_xml(f'<w:ins xmlns:w="{W[1:-1]}" w:id="7" w:author="A"><w:r><w:rPr><w:b/></w:rPr><w:t>liên </w:t></w:r><w:r><w:t>kết</w:t></w:r></w:ins>'))
        p._p.append(parse_xml(f'<w:del xmlns:w="{W[1:-1]}" w:id="8" w:author="B"><w:r><w:delText>cũ</w:delText></w:r></w:del>'))
        doc.save(self.source)
        before = E.tostring(self.xml(path=self.source).find('.//'+W+'del'))
        self.edit([self.link(url='https://example.com')])
        root = self.xml()
        self.assertEqual(E.tostring(root.find('.//'+W+'del')), before)
        ins = root.find('.//'+W+'ins')
        self.assertEqual(ins.get(W+'author'), 'A')
        self.assertEqual(''.join(ins.itertext()), 'liên kết')
        self.assertEqual(len(ins.findall(W+'hyperlink')), 2)
        self.assertEqual(read_docx(self.out)['blocks'][0]['changes'], read_docx(self.source)['blocks'][0]['changes'])
        with ZipFile(self.source) as a, ZipFile(self.out) as b:
            self.assertEqual(set(a.namelist()), set(b.namelist()))
            for name in a.namelist():
                if name not in {'word/document.xml', 'word/_rels/document.xml.rels'}:
                    self.assertEqual(a.read(name), b.read(name), name)

    def test_toc_field_levels_position_update(self):
        before = Document(self.source).paragraphs[0].text
        doc = Document(self.source)
        doc.settings.element.append(parse_xml(f'<w:compat xmlns:w="{W[1:-1]}"/>'))
        doc.save(self.source)
        self.edit([{'op': 'toc', 'before': 1, 'min_level': 2, 'max_level': 4}])
        p = self.xml().find('.//'+W+'body/'+W+'p')
        self.assertEqual(p.find('.//'+W+'instrText').text, ' TOC \\o "2-4" \\h \\z \\u ')
        self.assertEqual([x.get(W+'fldCharType') for x in p.iter(W+'fldChar')], ['begin', 'separate', 'end'])
        self.assertEqual(self.xml('word/settings.xml').find(W+'updateFields').get(W+'val'), 'true')
        settings = self.xml('word/settings.xml')
        self.assertLess(list(settings).index(settings.find(W+'updateFields')), list(settings).index(settings.find(W+'compat')))
        self.assertEqual(Document(self.out).paragraphs[1].text, before)
        self.edit([{'op': 'toc', 'before': 1}, {'op': 'toc', 'before': 2}])
        self.assertEqual(len(self.xml('word/settings.xml').findall(W+'updateFields')), 1)

    def test_refuses_bad_links_and_partial_existing_link(self):
        for url in ('file:///tmp/a', 'javascript:alert(1)', 'ftp://example.com', 'https:', 'mailto:', 'https://example.com/ bad'):
            with self.subTest(url=url), self.assertRaises(ValueError):
                self.edit([self.link(url=url)])
        for fields in ({'bookmark': 'Missing'}, {'url': 'https://x.test', 'bookmark': 'Missing'}, {},
                       {'action': 'remove'}, {'action': 'update', 'url': 'https://x.test'}, {'occurrence': True, 'url': 'https://x.test'}):
            with self.subTest(fields=fields), self.assertRaises(ValueError):
                self.edit([self.link(**fields)])
        with self.assertRaisesRegex(ValueError, 'complete hyperlink'):
            self.edit([self.link(url='https://x.test'), {**self.link(action='remove'), 'find': 'liên'}])
        with self.assertRaisesRegex(ValueError, 'already linked'):
            self.edit([self.link(url='https://x.test'), self.link(url='https://y.test')])

    def test_ambiguous_text_occurrence(self):
        doc = Document(self.source)
        doc.paragraphs[0].text = 'X X'
        doc.save(self.source)
        with self.assertRaisesRegex(ValueError, 'Ambiguous'):
            self.edit([{**self.link(url='https://x.test'), 'find': 'X'}])
        self.edit([{**self.link(url='https://x.test'), 'find': 'X', 'occurrence': 2}])
        self.assertEqual(read_docx(self.out, {'styles': True})['blocks'][0]['runs'],
                         [{'text': 'X '}, {'link': 'https://x.test', 'text': 'X'}])

    def test_refuses_bookmark_names_duplicates_toc_bounds(self):
        for name in ('', '1Bad', 'bad name', 'bad-name', 'A'*41):
            with self.subTest(name=name), self.assertRaises(ValueError):
                self.edit([{'op': 'bookmark', 'name': name, 'target': {'paragraph': 1}}])
        with self.assertRaisesRegex(ValueError, 'already exists'):
            self.edit([{'op': 'bookmark', 'name': 'Here', 'target': {'paragraph': 1}},
                       {'op': 'bookmark', 'name': 'here', 'target': {'paragraph': 1}}])
        for op in ({'min_level': 0}, {'min_level': 4, 'max_level': 3}, {'max_level': 10}, {'before': 9999}, {'max_level': True}):
            with self.subTest(op=op), self.assertRaises(ValueError):
                self.edit([{'op': 'toc', 'before': 1, **op}])

    def test_cli_edit_verify_read(self):
        spec = self.root/'links.json'
        spec.write_text(json.dumps({'schema_version': 1, 'operations': [self.link(url='https://example.com')]}))
        for args in (['edit', '--input', str(self.source), '--spec', str(spec), '--output', str(self.out)],
                     ['verify', '--input', str(self.out), '--source', str(self.source)],
                     ['read', '--input', str(self.out), '--styles']):
            result = subprocess.run([sys.executable, '-P', str(ROOT/'office.py'), *args], capture_output=True, text=True)
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertIsInstance(json.loads(result.stdout), dict)

    def test_package_keeps_orphan_parts_and_content_types(self):
        patched = self.root/'orphan.docx'
        ct = '{http://schemas.openxmlformats.org/package/2006/content-types}'
        with ZipFile(self.source) as a, ZipFile(patched, 'w') as b:
            for info in a.infolist():
                data = a.read(info.filename)
                if info.filename == '[Content_Types].xml':
                    root = E.fromstring(data)
                    x = E.SubElement(root, ct+'Override')
                    x.set('PartName', '/orphan.xml')
                    x.set('ContentType', 'application/xml')
                    data = E.tostring(root)
                b.writestr(info, data)
            b.writestr('orphan.xml', b'<keep attr="verbatim" />')
            b.writestr('[trash]/data.bin', b'\x00\xffpreserve')
        self.edit([self.link(url='https://example.com'), {'op': 'toc', 'before': 1}], patched)
        with ZipFile(patched) as a, ZipFile(self.out) as b:
            for name in a.namelist():
                if name not in {'word/document.xml', 'word/_rels/document.xml.rels', 'word/settings.xml', '[Content_Types].xml'}:
                    self.assertEqual(a.read(name), b.read(name), name)
            root = E.fromstring(b.read('[Content_Types].xml'))
            self.assertTrue(any(x.get('PartName') == '/orphan.xml' for x in root))

    def test_refuses_fields_and_keeps_source_on_failure(self):
        doc = Document(self.source)
        p = doc.paragraphs[0]
        p.clear()
        for xml in ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
                    '<w:r><w:instrText> REF Here </w:instrText></w:r>',
                    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
                    '<w:r><w:t>liên kết</w:t></w:r>',
                    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'):
            p._p.append(parse_xml(xml.replace('<w:r>', f'<w:r xmlns:w="{W[1:-1]}">', 1)))
        doc.save(self.source)
        original = self.source.read_bytes()
        with self.assertRaisesRegex(ValueError, 'field'):
            self.edit([self.link(url='https://example.com')])
        with self.assertRaisesRegex(ValueError, 'referenced by field'):
            self.edit([{'op': 'bookmark', 'name': 'Here', 'target': {'paragraph': 1}},
                       {'op': 'bookmark', 'action': 'rename', 'name': 'Here', 'new_name': 'There'}])
        self.assertEqual(self.source.read_bytes(), original)
        self.assertFalse(self.out.exists())

    def test_refuses_bookmark_rename_collision_and_missing_end(self):
        with self.assertRaisesRegex(ValueError, 'already exists'):
            self.edit([{'op': 'bookmark', 'name': 'One', 'target': {'paragraph': 1}},
                       {'op': 'bookmark', 'name': 'Two', 'target': {'paragraph': 2}},
                       {'op': 'bookmark', 'action': 'rename', 'name': 'One', 'new_name': 'Two'}])
        doc = Document(self.source)
        doc.paragraphs[0]._p.append(parse_xml(f'<w:bookmarkStart xmlns:w="{W[1:-1]}" w:id="4" w:name="Broken"/>'))
        doc.save(self.source)
        with self.assertRaisesRegex(ValueError, 'matching end'):
            self.edit([{'op': 'bookmark', 'action': 'remove', 'name': 'Broken'}])

    def test_link_in_run_with_tabs_and_page_break_preserves_xml(self):
        doc = Document(self.source)
        p = doc.paragraphs[0]
        p.clear()
        p._p.append(parse_xml(f'<w:r xmlns:w="{W[1:-1]}" w:rsidR="00112233"><w:rPr><w:b/></w:rPr><w:t>A</w:t><w:tab/><w:t>liên kết</w:t><w:br w:type="page"/><w:t>Z</w:t><w:br/><w:t>End</w:t></w:r>'))
        doc.save(self.source)
        self.edit([self.link(url='https://example.com')])
        root = self.xml()
        p = root.find('.//'+W+'body/'+W+'p')
        self.assertEqual(read_docx(self.out)['blocks'][0]['text'], 'A\tliên kếtZ\nEnd')
        self.assertEqual([x.get(W+'type') for x in p.iter(W+'br')], ['page', None])
        self.assertEqual(len(list(p.iter(W+'tab'))), 1)
        self.assertTrue(all(x.get(W+'rsidR') == '00112233' for x in p.iter(W+'r')))
        self.assertTrue(all(x.find(W+'rPr/'+W+'b') is not None for x in p.iter(W+'r')))
        self.edit([self.link(url='https://example.com'), self.link(action='remove')])
        self.assertTrue(compare(self.source, self.out)['identical_content'])

    def test_bookmark_rename_ignores_unrelated_field_and_external_anchor(self):
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        doc = Document(self.source)
        p = doc.paragraphs[0]
        p._p.append(parse_xml(f'<w:fldSimple xmlns:w="{W[1:-1]}" w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>'))
        rid = doc.part.relate_to('https://example.com', RT.HYPERLINK, is_external=True)
        p._p.append(parse_xml(f'<w:hyperlink xmlns:w="{W[1:-1]}" xmlns:r="{R[1:-1]}" r:id="{rid}" w:anchor="PAGE"><w:r><w:t>external</w:t></w:r></w:hyperlink>'))
        doc.save(self.source)
        self.edit([{'op': 'bookmark', 'name': 'PAGE', 'target': {'paragraph': 1}},
                   {'op': 'bookmark', 'action': 'rename', 'name': 'PAGE', 'new_name': 'Renamed'}])
        root = self.xml()
        self.assertEqual(root.find('.//'+W+'bookmarkStart').get(W+'name'), 'Renamed')
        self.assertEqual(root.find('.//'+W+'hyperlink').get(W+'anchor'), 'PAGE')
