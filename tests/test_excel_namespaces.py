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


if __name__ == '__main__':
    unittest.main()
