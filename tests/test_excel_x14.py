"""Ba feature x14, ánh xạ công thức/vùng và từ chối mở rộng lạ."""
import os
import copy
from pathlib import Path
import re
import sys
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import excel as x, excel_x14 as ext
import test_excel_structure_metadata as fixtures


class X14Tests(unittest.TestCase):
    setUpClass = classmethod(fixtures.StructureMetadataTests.setUpClass.__func__)
    tearDownClass = classmethod(fixtures.StructureMetadataTests.tearDownClass.__func__)
    source = fixtures.StructureMetadataTests.source
    roundtrip = fixtures.StructureMetadataTests.roundtrip

    def fixture(self, feature):
        source = self.source([dict(op='conditional_format', range='B2:B4', formula='A2>0', style={'fill': 'FF0000'})])
        p = x.Package(source)
        part = p.sheet(self.sheet)
        root = x.node('extLst')
        wrapper = x.E.SubElement(root, x.Q + 'ext', uri='{test}')
        container = x.E.SubElement(wrapper, ext.XQ + feature)
        rule = x.E.SubElement(container, ext.XQ + ext.FEATURES[feature])
        if feature == 'conditionalFormattings':
            x.E.SubElement(rule, ext.XQ + 'cfRule', type='expression', dxfId='0',
                           id='{00000000-0000-0000-0000-000000000001}')
        if feature == 'dataValidations':
            rule.set('type', 'list')
        if feature == 'sparklineGroups':
            rule = x.E.SubElement(x.E.SubElement(rule, ext.XQ + 'sparklines'), ext.XQ + 'sparkline')
        x.E.SubElement(rule, ext.MQ + 'f').text = '$A$2:$A$4'
        x.E.SubElement(rule, ext.MQ + 'sqref').text = 'B2:B4'
        p.put(part, x.set_element(p.read(part), 'extLst', root, append=True))
        out = self.root / 'x14-source.xlsx'
        p.save(out)
        p.close()
        return out

    def strip_extensions(self, p):
        for part in p.sheets().values():
            raw = p.read(part)
            span = ext.top_extension_span(raw)
            if span:
                raw = raw[:span[0]] + raw[span[1]:]
            raw = re.sub(rb'<conditionalFormatting\b[^>]*(?:/>|>.*?</conditionalFormatting>)', b'', raw, flags=re.S)
            p.put(part, raw)
        styles = x.xml(p.read('xl/styles.xml'))
        dxfs = styles.find(x.Q + 'dxfs')
        if dxfs is not None:
            dxfs[:] = []
        p.put('xl/styles.xml', x.dump(styles))

    def test_three_features_restore_refs_formulas_and_dxf(self):
        for feature in ext.FEATURES:
            with self.subTest(feature=feature):
                source = self.fixture(feature)
                output = self.roundtrip(source, [dict(op='insert_rows', sheet=self.sheet, index=1)], self.strip_extensions)
                p = x.Package(output)
                payload = ext.capture(p, p.sheet(self.sheet))
                self.assertEqual([e.text for e in payload['ext'].iter(ext.MQ + 'sqref')], ['B3:B5'])
                self.assertEqual([e.text for e in payload['ext'].iter(ext.MQ + 'f')], ['$A$3:$A$5'])
                self.assertEqual(payload['base'][0].get('sqref'), 'B3:B5')
                self.assertTrue(payload['dxfs'])
                p.close()

    def test_delete_move_copy_rename_and_refusal(self):
        source = self.fixture('dataValidations')
        p = x.Package(source)
        payload = ext.capture(p, p.sheet(self.sheet))
        p.close()
        moved = copy.deepcopy(payload)
        moved['base'][0].find(x.Q + 'cfRule/' + x.Q + 'formula').text = '$A$2>0'
        ext.map_payload(moved, self.sheet, dict(op='move_rows', sheet=self.sheet, start=2, count=3, destination=10))
        self.assertEqual(next(moved['ext'].iter(ext.MQ + 'sqref')).text, 'B10:B12')
        self.assertEqual(next(moved['ext'].iter(ext.MQ + 'f')).text, '$A$10:$A$12')
        deleted = copy.deepcopy(payload)
        ext.map_payload(deleted, self.sheet, dict(op='delete_rows', sheet=self.sheet, index=2, count=3))
        self.assertEqual(len(deleted['ext']), 0)
        copied = copy.deepcopy(payload)
        next(copied['ext'].iter(ext.MQ + 'f')).text = "'" + self.sheet + "'!$A$2"
        ext.map_payload(copied, self.sheet, dict(op='rename_sheet', sheet=self.sheet, name='Renamed'))
        self.assertEqual(next(copied['ext'].iter(ext.MQ + 'f')).text, "'Renamed'!$A$2")
        next(payload['ext'].iter(ext.MQ + 'f')).text = 'A2'
        with self.assertRaisesRegex(ValueError, 'validation tương đối'):
            ext.map_payload(payload, self.sheet, dict(op='move_rows', sheet=self.sheet, start=2, count=3, destination=10))
        source = self.fixture('conditionalFormattings')
        p = x.Package(source)
        state = x.structural_metadata(p, [dict(op='copy_sheet', sheet=self.sheet, name='Copy')])
        old = next(state[self.sheet]['x14']['ext'].iter(ext.XQ + 'cfRule')).get('id')
        new = next(state['Copy']['x14']['ext'].iter(ext.XQ + 'cfRule')).get('id')
        self.assertNotEqual(old, new)
        p.close()

    def test_unknown_x14_refused_and_streaming_capture(self):
        source = self.fixture('dataValidations')
        p = x.Package(source)
        original_xml = x.xml
        def no_sheet_dom(raw):
            if b'<worksheet' in raw:
                self.fail('Không dựng DOM toàn sheet')
            return original_xml(raw)
        with patch.object(x, 'xml', side_effect=no_sheet_dom):
            self.assertIsNotNone(ext.capture(p, p.sheet(self.sheet)))
        part = p.sheet(self.sheet)
        raw = p.read(part).replace(b'dataValidations', b'unknownFeature')
        p.put(part, raw)
        p.save(self.root / 'unknown-x14.xlsx')
        p.close()
        with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
            with self.assertRaisesRegex(ValueError, 'x14.*LibreOffice.*mất'):
                x.run_uno(self.root / 'unknown-x14.xlsx', self.root / 'refused.xlsx',
                          [dict(op='insert_rows', sheet=self.sheet, index=1)])

    def test_edge_sqref_keeps_last_row_and_column(self):
        for ref, axis, expected in [('D105:E1048576', 'rows', 'D106:E1048576'),
                                    ('D105:XFD106', 'columns', 'E105:XFD106')]:
            source = self.fixture('dataValidations')
            p = x.Package(source)
            part = p.sheet(self.sheet)
            payload = ext.capture(p, part)
            next(payload['ext'].iter(ext.MQ + 'sqref')).text = ref
            ext.restore(p, part, payload)
            edge = self.root / 'edge-x14.xlsx'
            p.save(edge)
            p.close()
            output = self.roundtrip(edge, [dict(op='insert_' + axis, sheet=self.sheet, index=1)],
                                    self.strip_extensions)
            p = x.Package(output)
            self.assertEqual(next(ext.capture(p, p.sheet(self.sheet))['ext'].iter(ext.MQ + 'sqref')).text,
                             expected)
            p.close()

    def test_real_samples_metadata_roundtrip_without_disclosing_content(self):
        sources = sorted(Path(os.environ.get('OFFICE_TEST_SAMPLES') or 'tests/samples').glob('x14[0-3].xlsx'))
        if len(sources) != 4:
            self.skipTest('Không có đủ bốn bản chép')
        for index, source in enumerate(sources):
            with self.subTest(fixture=index):
                p = x.Package(source)
                try:
                    x.normalize_worksheets(p)
                    payloads = {name: ext.capture(p, part) for name, part in p.sheets().items()}
                    self.assertTrue(any(payloads.values()))
                    for name, payload in payloads.items():
                        if payload is None:
                            continue
                        before = copy.deepcopy(payload)
                        ext.map_payload(payload, name, dict(op='insert_rows', sheet=name, index=1))
                        ext.map_payload(payload, name, dict(op='delete_rows', sheet=name, index=1))
                        signature = lambda b: [(e.tag, dict(e.attrib), e.text) for e in b['ext'].iter()]
                        self.assertTrue(signature(before) == signature(payload), 'Metadata phải roundtrip')
                        ext.restore(p, p.sheet(name), payload)
                        self.assertTrue(signature(ext.capture(p, p.sheet(name))) == signature(payload),
                                        'Đọc lại metadata phải trùng')
                except Exception:
                    raise AssertionError('Metadata mẫu thật thất bại; đã ẩn dữ liệu') from None
                finally:
                    p.close()


if __name__ == '__main__':
    unittest.main()
