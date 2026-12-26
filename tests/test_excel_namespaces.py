"""Hồi quy namespace worksheet và giữ extension bằng engine giả, không cần UNO."""

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import excel

X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
XM = 'http://schemas.microsoft.com/office/excel/2006/main'
MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'


class WorksheetNamespaceTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.root = Path(cls.tmp.name)
        cls.base = cls.root / 'base.xlsx'
        subprocess.run([sys.executable, '-P', str(ROOT / 'office.py'), 'create',
                        '--format', 'xlsx', '--input', str(ROOT / 'native/examples/budget.xlsx.json'),
                        '--output', str(cls.base)], check=True, capture_output=True)
        p = excel.Package(cls.base)
        try:
            cls.sheet = next(iter(p.sheets()))
        finally:
            p.close()

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def fixture(self, prefixed=False, extension=None):
        root = excel.E.Element(excel.Q + 'worksheet', nsmap={
            ('x' if prefixed else None): excel.NS, 'xm': XM, 'future': X14, 'mc': MC})
        root.set('{' + MC + '}Ignorable', 'future')
        data = excel.E.SubElement(root, excel.Q + 'sheetData')
        row = excel.E.SubElement(data, excel.Q + 'row', r='1')
        for address in ('A1', 'B1', 'C1'):
            cell = excel.E.SubElement(row, excel.Q + 'c', r=address)
            excel.E.SubElement(cell, excel.Q + 'f').text = '1+1'
            excel.E.SubElement(cell, excel.Q + 'v').text = '0'
        if extension:
            extensions = excel.E.SubElement(root, excel.Q + 'extLst')
            ext = excel.E.SubElement(extensions, excel.Q + 'ext', uri='{TEST}')
            feature = excel.E.SubElement(ext, '{' + X14 + '}' + extension)
            excel.E.SubElement(feature, '{' + XM + '}f').text = 'A1:A3'
            excel.E.SubElement(feature, '{' + XM + '}sqref').text = 'C1'
        source = self.root / 'source.xlsx'
        p = excel.Package(self.base)
        try:
            p.put(p.sheet(self.sheet), excel.dump(root))
            p.save(source)
        finally:
            p.close()
        return source

    def engine(self, command, **kwargs):
        request = json.loads(Path(command[-1]).read_text())
        p = excel.Package(request['source'])
        try:
            part = p.sheet(self.sheet)
            root = excel.xml(p.read(part))
            self.assertTrue(all(e.prefix is None for e in root.iter()
                                if isinstance(e.tag, str) and e.tag.startswith(excel.Q)))
            if not request['operations']:
                # Giả lập mất extension trong quá trình LO xuất và thay cache nhiều kiểu.
                ext = root.find(excel.Q + 'extLst')
                if ext is not None:
                    root.remove(ext)
                cells = list(root.iter(excel.Q + 'c'))
                for cell, typ, value in zip(cells, (None, 'str', 'b'), ('2', 'Kết quả', '1')):
                    if typ:
                        cell.set('t', typ)
                    cell.find(excel.Q + 'v').text = value
                p.put(part, excel.dump(root))
            p.save(request['output'])
        finally:
            p.close()
        return subprocess.CompletedProcess(command, 0, '{"calculate_all": true}', '')

    def test_recalculate_keeps_extensions_from_source_for_both_namespace_forms(self):
        for prefixed in (False, True):
            for feature in ('conditionalFormattings', 'dataValidations', 'sparklineGroups'):
                with self.subTest(prefixed=prefixed, feature=feature):
                    source = self.fixture(prefixed, feature)
                    original = source.read_bytes()
                    output = self.root / 'recalculated.xlsx'
                    with patch.object(excel, '_runtime', return_value=('unused', 'unused')), \
                         patch.object(excel.subprocess, 'run', side_effect=self.engine):
                        receipt = excel.recalculate(source, output)
                    self.assertEqual(source.read_bytes(), original)
                    self.assertEqual(receipt['cached_formula_cells'], 3)
                    p = excel.Package(source)
                    q = excel.Package(output)
                    try:
                        before = excel.xml(p.read(p.sheet(self.sheet)))
                        after = excel.xml(q.read(q.sheet(self.sheet)))
                        signature = lambda r: [(e.tag, dict(e.attrib), e.text) for e in r.iter()
                                               if isinstance(e.tag, str) and not e.tag.startswith(excel.Q)]
                        self.assertEqual(signature(before), signature(after))
                        self.assertEqual(after.get('{' + MC + '}Ignorable'), 'future')
                        self.assertEqual(after.nsmap['future'], X14)
                        cells = list(excel.scan_cells(q, q.sheet(self.sheet)))
                        self.assertEqual([c[1] for c in cells], [2, 'Kết quả', True])
                        for part in p.z.namelist():
                            if part != p.sheet(self.sheet):
                                self.assertEqual(p.read(part), q.read(part))
                    finally:
                        p.close()
                        q.close()

    def test_structural_refuses_x14_before_engine_even_with_alias(self):
        for prefixed in (False, True):
            for feature in ('conditionalFormattings', 'dataValidations', 'sparklineGroups'):
                with self.subTest(prefixed=prefixed, feature=feature):
                    source = self.fixture(prefixed, feature)
                    with patch.object(excel, '_runtime', side_effect=AssertionError('Engine không được chạy')):
                        with self.assertRaisesRegex(ValueError, 'x14.*LibreOffice.*mất'):
                            excel.run_uno(source, self.root / 'refused.xlsx', [
                                dict(op='insert_rows', sheet=self.sheet, index=100)])

    def test_structural_normalizes_main_prefix_before_metadata_and_engine(self):
        source = self.fixture(prefixed=True)
        output = self.root / 'structural.xlsx'
        with patch.object(excel, '_runtime', return_value=('unused', 'unused')), \
             patch.object(excel.subprocess, 'run', side_effect=self.engine):
            excel.run_uno(source, output, [dict(op='insert_rows', sheet=self.sheet, index=100)])
        p = excel.Package(output)
        try:
            self.assertEqual(len(list(excel.scan_cells(p, p.sheet(self.sheet)))), 3)
        finally:
            p.close()

    def test_default_namespace_guards_do_not_build_a_worksheet_dom(self):
        source = self.fixture(extension=None)
        p = excel.Package(source)
        try:
            part = p.sheet(self.sheet)
            root = excel.xml(p.read(part))
            ext = excel.E.SubElement(root, excel.Q + 'extLst')
            excel.E.SubElement(ext, '{urn:metadata}keep')
            p.put(part, excel.dump(root))
            parse = excel.xml

            def no_sheet_dom(raw):
                if b'<worksheet' in raw:
                    self.fail('Guard không được dựng DOM toàn worksheet')
                return parse(raw)

            with patch.object(excel, 'xml', side_effect=no_sheet_dom):
                self.assertFalse(excel.normalize_worksheets(p, structural=True))
            p.save(self.root / 'streaming.xlsx')
        finally:
            p.close()
        with patch.object(excel, 'xml', side_effect=no_sheet_dom), \
             patch.object(excel, '_runtime', side_effect=RuntimeError('Qua guard')):
            with self.assertRaisesRegex(RuntimeError, 'Qua guard'):
                excel.run_uno(self.root / 'streaming.xlsx', self.root / 'unused.xlsx')

    def test_streaming_guard_keeps_dtd_refusal(self):
        raw = (f'<!DOCTYPE worksheet [<!ENTITY f "1+1">]><worksheet xmlns="{excel.NS}">'
               '<sheetData><row r="1"><c r="A1"><f>&f;</f><v>2</v></c></row>'
               '</sheetData></worksheet>').encode()
        with self.assertRaisesRegex(ValueError, 'DTD'):
            list(excel.iter_elements(raw))

    def test_local_edit_then_recalculate_accepts_prefixed_main_and_x14(self):
        source = self.fixture(prefixed=True, extension='sparklineGroups')
        original = source.read_bytes()
        output = self.root / 'edited.xlsx'
        with patch.object(excel, '_runtime', return_value=('unused', 'unused')), \
             patch.object(excel.subprocess, 'run', side_effect=self.engine):
            excel.edit(source, output, {'operations': [
                dict(op='set_cells', sheet=self.sheet, cells={'E1': 9})]})
        p = excel.Package(output)
        try:
            root = excel.xml(p.read(p.sheet(self.sheet)))
            self.assertIsNotNone(root.find('.//{' + X14 + '}sparklineGroups'))
            values = {c[0]: c[1] for c in excel.scan_cells(p, p.sheet(self.sheet))}
            self.assertEqual(values['E1'], 9)
        finally:
            p.close()
        self.assertEqual(source.read_bytes(), original)

    def test_normalization_keeps_qnames_attributes_and_local_namespace_scopes(self):
        raw = (f'<x:worksheet xmlns:x="{excel.NS}" xmlns:mc="{MC}" mc:Ignorable="x">'
               f'<x:sheetData><a:row xmlns:a="{excel.NS}" r="1" x:custom="x:c">'
               '<a:c r="A1"><a:f>1&lt;2</a:f></a:c></a:row></x:sheetData>'
               '<foreign xmlns="urn:foreign"><child/></foreign>'
               '<unqualified><child/></unqualified></x:worksheet>').encode()
        before = excel.xml(raw)
        after = excel.xml(excel.normalize_worksheet(raw))
        signature = lambda r: [(e.tag, dict(e.attrib), e.text, e.tail) for e in r.iter()]
        self.assertEqual(signature(before), signature(after))
        self.assertTrue(all(e.prefix is None for e in after.iter()
                            if e.tag.startswith(excel.Q)))
        self.assertEqual(after.nsmap['x'], excel.NS)
        self.assertEqual(excel.normalize_worksheet(excel.dump(after)), excel.dump(after))

    def test_cache_row_understands_inherited_extension_namespace(self):
        raw = (f'<worksheet xmlns="{excel.NS}" xmlns:xm="{XM}"><sheetData>'
               '<row r="1"><c r="A1"><f>1+1</f><v>0</v><extLst><ext uri="{TEST}">'
               '<xm:f>A1:A3</xm:f></ext></extLst></c></row></sheetData></worksheet>').encode()
        result, count = excel._cache_rows(raw, {'A1': (2, True)}, 'fixture')
        self.assertEqual(count, 1)
        root = excel.xml(result)
        self.assertEqual(root.findtext('.//{' + XM + '}f'), 'A1:A3')
        self.assertEqual(root.findtext('.//' + excel.Q + 'v'), '2')

    def test_dimensions_and_cell_edit_keep_inherited_namespace_aliases(self):
        ac = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac'
        raw = (f'<worksheet xmlns="{excel.NS}" xmlns:ac="{ac}">'
               '<sheetFormatPr defaultRowHeight="15" ac:dyDescent="0.25"/><sheetData>'
               '<row r="1" ht="24" ac:dyDescent="0.25"><c r="A1"><v>1</v></c></row>'
               '</sheetData></worksheet>').encode()
        state = excel.dimension_metadata(raw)
        self.assertEqual(state['rows'], {1: {'ht': '24'}})
        result = excel.restore_dimensions(raw, state)
        result = excel.patch_cells(result, {'A1': 2})
        root = excel.xml(result)
        self.assertEqual(root.find(excel.Q + 'sheetFormatPr').get('{' + ac + '}dyDescent'), '0.25')
        row = root.find('.//' + excel.Q + 'row')
        self.assertEqual(row.get('{' + ac + '}dyDescent'), '0.25')
        self.assertEqual(row.get('ht'), '24')
        self.assertEqual(row.findtext(f'{excel.Q}c/{excel.Q}v'), '2')
        p = excel.Package(self.base)
        try:
            part = p.sheet(self.sheet)
            p.put(part, raw)
            excel.local_operation(p, dict(op='row_height', sheet=self.sheet, start=1, end=1, height=30))
            excel.local_operation(p, dict(op='copy_range', sheet=self.sheet, range='A1', destination='B2'))
            excel.local_operation(p, dict(op='table', sheet=self.sheet, range='A1:A2', name='AliasTable'))
            root = excel.xml(p.read(part))
            self.assertEqual(root.find('.//' + excel.Q + 'row').get('ht'), '30')
            self.assertEqual(root.find(f'.//{excel.Q}c[@r="B2"]/{excel.Q}v').text, '1')
        finally:
            p.close()

    def test_prefixed_or_escaped_external_formula_still_refused(self):
        for workbook in (False, True):
            source = self.fixture(prefixed=True)
            p = excel.Package(source)
            try:
                part = 'xl/workbook.xml' if workbook else p.sheet(self.sheet)
                root = excel.xml(p.read(part))
                if workbook:
                    names = excel.E.SubElement(root, excel.Q + 'definedNames')
                    f = excel.E.SubElement(names, excel.Q + 'definedName', name='External')
                else:
                    f = root.find('.//' + excel.Q + 'f')
                f.text = 'WEBSERVICE("https://example.invalid")'
                raw = excel.dump(root).replace(b'WEBSERVICE', b'WEB&#83;ERVICE')
                p.put(part, raw)
                p.save(self.root / 'external.xlsx')
            finally:
                p.close()
            with patch.object(excel, '_runtime', side_effect=AssertionError('Engine không được chạy')):
                with self.assertRaisesRegex(ValueError, 'dữ liệu ngoài'):
                    excel.run_uno(self.root / 'external.xlsx', self.root / 'refused.xlsx')


PREFIX = f'xmlns:x="{excel.NS}"'
ALIAS = f'<x:worksheet {PREFIX}><a:row xmlns:a="{excel.NS}" x:k="x:v"><a:c/></a:row>'


def tree_move(raw):
    # Thuật toán cũ (chuyển cây sang root mới), giữ làm chuẩn đối chiếu ý nghĩa.
    root = excel.xml(raw)
    result = excel.E.Element(root.tag, dict(root.attrib), nsmap={
        None: excel.NS, **{k: v for k, v in root.nsmap.items() if k is not None}})
    result.text = root.text
    for el in root.iter():
        if isinstance(el.tag, str) and excel.E.QName(el).namespace is None:
            el.set('xmlns', '')
    result.extend(root)
    return excel.dump(result)


def meaning(raw):
    root = excel.xml(raw)
    return root.nsmap.get('x'), [(e.tag, dict(e.attrib), e.text, e.tail) for e in root.iter()]


class PrefixRewriteTests(unittest.TestCase):
    CASES = {
        'thường': f'<x:worksheet {PREFIX}><x:sheetData><x:row r="1"><x:c r="A1" t="str">'
                  '<x:v>a&amp;&lt;&gt;&#13;\tz</x:v></x:c><x:c r="B1"></x:c></x:row>'
                  '</x:sheetData></x:worksheet>',
        'extLst x14/xm': f'<x:worksheet {PREFIX} xmlns:mc="{MC}" xmlns:f="{X14}" mc:Ignorable="f">'
                         f'<x:extLst><x:ext uri="u"><f:a><xm:f xmlns:xm="{XM}">A1</xm:f></f:a>'
                         '</x:ext></x:extLst></x:worksheet>',
        'alias': ALIAS + '</x:worksheet>',
        'prefix khai lại': f'<x:worksheet {PREFIX}><x:c><x:d xmlns:x="urn:o" x:k="1"/></x:c></x:worksheet>',
        'không namespace': f'<x:worksheet {PREFIX}><u><w/><x:c><u k="1"/></x:c></u></x:worksheet>',
        'default của extension': f'<x:worksheet {PREFIX}><f xmlns="urn:f"><g/><x:c><g/></x:c></f></x:worksheet>',
        'default ở root': f'<x:worksheet {PREFIX} xmlns="urn:f"><g><x:c/></g></x:worksheet>',
        'CDATA, comment, PI': f'<!--ngoài--><x:worksheet {PREFIX}><!--<x:c>--><?p <x:v>?>'
                              '<x:v><![CDATA[<x:c>&]]></x:v></x:worksheet>',
        'attribute namespace chính': f'<x:worksheet {PREFIX} x:a="1"><x:c x:b="x:c"/></x:worksheet>',
        'ISO-8859-1': f'<?xml version="1.0" encoding="ISO-8859-1"?><x:worksheet {PREFIX}><x:v>é</x:v></x:worksheet>',
        'windows-1258': f'<?xml version="1.0" encoding="windows-1258"?><x:worksheet {PREFIX}><x:v>đ</x:v></x:worksheet>',
        'nháy đơn và khoảng trắng': f"<?xml version='1.0'?>\n<x:worksheet xmlns:x='{excel.NS}' >"
                                    "<x:c  r = 'A\"1'\n s='a&#10;b\nc&#9;' ></x:c ></x:worksheet >",
    }

    def test_space_preserve_and_alternate_content_survive(self):
        raw = (f'<x:worksheet {PREFIX} xmlns:mc="{MC}" xmlns:e="urn:e" mc:Ignorable="e">'
               '<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is>'
               '<x:t xml:space="preserve">  a  </x:t></x:is></x:c></x:row></x:sheetData>'
               '<mc:AlternateContent><mc:Choice Requires="e"><x:pageMargins left="1"/></mc:Choice>'
               '<mc:Fallback><x:pageMargins left="2"/></mc:Fallback></mc:AlternateContent>'
               '</x:worksheet>').encode()
        result = excel.normalize_worksheet(raw)
        self.assertEqual(meaning(result), meaning(raw))
        self.assertIn(b'<t xml:space="preserve">  a  </t>', result)
        self.assertIn(b'<mc:Choice Requires="e"><pageMargins left="1"/></mc:Choice>', result)
        self.assertEqual(excel.xml(result).nsmap['e'], 'urn:e')

    def test_rewrite_keeps_the_meaning_of_the_tree_move(self):
        for name, text in self.CASES.items():
            with self.subTest(name):
                encoding = {'ISO-8859-1': 'latin-1', 'windows-1258': 'cp1258'}.get(name, 'utf-8')
                raw = text.encode(encoding)
                result = excel.normalize_worksheet(raw)
                self.assertEqual(meaning(result), meaning(raw))
                # Hai ca này cách chuyển cây làm đổi namespace, nên chỉ đối chiếu với nguồn.
                if name not in ('default ở root', 'không namespace'):
                    self.assertEqual(meaning(result), meaning(tree_move(raw)))
                self.assertTrue(all(e.prefix is None for e in excel.xml(result).iter()
                                    if isinstance(e.tag, str) and e.tag.startswith(excel.Q)))
                self.assertEqual(excel.normalize_worksheet(result), result)

    def test_simple_sheet_is_written_byte_for_byte_as_before(self):
        for name in ('thường', 'extLst x14/xm', 'CDATA, comment, PI'):
            raw = self.CASES[name].encode()
            self.assertEqual(excel.normalize_worksheet(raw), tree_move(raw))

    def test_utf16_is_left_unchanged(self):
        raw = self.CASES['thường'].encode('utf-16')
        self.assertIs(excel.normalize_worksheet(raw), raw)

    def test_broken_or_dtd_input_is_still_refused(self):
        with self.assertRaises(excel.E.XMLSyntaxError):
            excel.normalize_worksheet(f'<x:worksheet {PREFIX}><x:c/><y:c/></x:worksheet>'.encode())
        with self.assertRaisesRegex(ValueError, 'DTD'):
            excel.normalize_worksheet(f'<!DOCTYPE w><x:worksheet {PREFIX}/>'.encode())

    def test_scaling_builds_no_tree_and_calls_grow_linearly(self):
        def measure(rows):
            raw = (f'<x:worksheet {PREFIX}><x:sheetData>' + '<x:row><x:c><x:v>1</x:v></x:c></x:row>' * rows
                   + '</x:sheetData></x:worksheet>').encode()
            calls = [0]

            def count(frame, event, arg):
                calls[0] += event in ('call', 'c_call')

            refuse = AssertionError('Không được dựng hay chuyển cây XML')
            with patch.object(excel, 'xml', side_effect=refuse), \
                 patch.object(excel.E, 'Element', side_effect=refuse):
                previous = sys.getprofile()
                sys.setprofile(count)
                try:
                    result = excel.normalize_worksheet(raw)
                finally:
                    sys.setprofile(previous)
            self.assertLess(len(result), len(raw) + 200)
            return calls[0]

        self.assertLess(measure(4000), measure(1000) * 4.5)


if __name__ == '__main__':
    unittest.main()
