"""Lỗi nguồn được giữ theo vị trí/mã, lỗi mới vẫn chặn, không cần UNO."""
from pathlib import Path
import sys
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import excel as x
import test_excel_structure_metadata as fixtures


class ExistingErrorsTests(unittest.TestCase):
    setUpClass = classmethod(fixtures.StructureMetadataTests.setUpClass.__func__)
    tearDownClass = classmethod(fixtures.StructureMetadataTests.tearDownClass.__func__)
    roundtrip = fixtures.StructureMetadataTests.roundtrip

    def error_file(self, name, errors, base=None, formula=True):
        p = x.Package(base or self.base)
        try:
            part = p.sheet(self.sheet)
            raw = x.patch_cells(p.read(part), {a: {'formula': 'NA()'} if formula else 0 for a in errors})
            def put(c):
                if c.get('r') in errors:
                    c.set('t', 'e')
                    v = c.find(x.Q + 'v')
                    if v is None:
                        v = x.E.SubElement(c, x.Q + 'v')
                    v.text = errors[c.get('r')]
            p.put(part, x.patch_cells(raw, transform=put))
            path = self.root / name
            p.save(path)
            return path
        finally:
            p.close()

    def test_existing_codes_json_and_no_source_refused(self):
        codes = ('#N/A', '#NAME?', '#REF!', '#DIV/0!', '#VALUE!', '#NUM!', '#NULL!')
        for formula in (True, False):
            source = self.error_file('errors.xlsx', {f'Z{i+1}': e for i, e in enumerate(codes)}, formula=formula)
            self.assertEqual(x.verify(source, source, {})['preexisting_error_cells'], len(codes))
            with self.assertRaisesRegex(ValueError, 'lỗi mới'):
                x.verify(None, source, {})

    def test_changed_code_new_position_and_unknown_function_refused(self):
        source = self.error_file('source-error.xlsx', {'Z1': '#N/A'})
        for errors in ({'Z1': '#REF!'}, {'Z2': '#N/A'}, {'Z3': '#NAME?'}):
            output = self.error_file('new-error.xlsx', errors, base=source)
            with self.assertRaisesRegex(ValueError, 'lỗi mới|đổi mã'):
                x.verify(source, output, {})
            with self.assertRaisesRegex(ValueError, 'lỗi mới|đổi mã'):
                x.transplant_caches(source, output, self.root / 'refused.xlsx')
        # Công thức nguồn có cache số đúng; engine không biết hàm rồi trả #NAME?.
        p = x.Package(self.base)
        raw = x.patch_cells(p.read(p.sheet(self.sheet)), {'Z3': {'formula': 'SUPPORTED_BY_EXCEL()'}})
        raw = x.patch_cells(raw, transform=lambda c: x.E.SubElement(c, x.Q + 'v').__setattr__('text', '42')
                            if c.get('r') == 'Z3' else None)
        p.put(p.sheet(self.sheet), raw)
        good = self.root / 'good-cache.xlsx'
        p.save(good)
        p.close()
        bad = self.error_file('unknown-function.xlsx', {'Z3': '#NAME?'}, base=good)
        with self.assertRaisesRegex(ValueError, 'lỗi mới'):
            x.verify(good, bad, {})

    def test_cache_transplant_keeps_error_type(self):
        source = self.error_file('cache-source.xlsx', {'Z1': '#N/A', 'Z2': '#REF!'})
        output = self.root / 'transplanted.xlsx'
        receipt = x.transplant_caches(source, source, output)
        self.assertEqual(receipt['preexisting_error_cells'], 2)
        self.assertEqual(x.verify(source, output, {})['preexisting_error_cells'], 2)
        p = x.Package(output)
        errors = [(a, v, typ) for a, v, _, typ, _ in x.scan_cells(p, p.sheet(self.sheet)) if a in {'Z1', 'Z2'}]
        p.close()
        self.assertEqual(errors, [('Z1', '#N/A', 'e'), ('Z2', '#REF!', 'e')])

    def test_structural_mapping_copy_rename_delete_and_move_overwrite(self):
        source = self.error_file('mapping.xlsx', {'Z2': '#N/A', 'Z8': '#REF!'})
        ops = [dict(op='copy_sheet', sheet=self.sheet, name='Copy'),
               dict(op='rename_sheet', sheet=self.sheet, name='Renamed'),
               dict(op='insert_rows', sheet='Copy', index=1),
               dict(op='move_rows', sheet='Renamed', start=2, count=1, destination=8),
               dict(op='delete_sheet', sheet=self.other)]
        baseline = x.existing_errors(source, ops)
        self.assertEqual(baseline['Copy'], {'Z3': '#N/A', 'Z9': '#REF!'})
        self.assertEqual(baseline['Renamed'], {'Z8': '#N/A'})
        self.assertNotIn(self.other, baseline)
        output = self.error_file('mapping-out.xlsx', {'Z3': '#N/A'})
        # Sai vị trí/mã chưa được mở rộng thành ngoại lệ chung.
        with self.assertRaisesRegex(ValueError, 'lỗi mới'):
            x.verify(source, output, {'operations': [dict(op='delete_rows', sheet=self.sheet, index=1)]})

    def test_run_uno_checks_mapped_error_before_accepting_engine(self):
        source = self.error_file('uno-source.xlsx', {'Z2': '#N/A'})
        def moved(p):
            part = p.sheet(self.sheet)
            raw = x.patch_cells(p.read(part), {'Z2': None, 'Z3': {'formula': 'NA()'}})
            def err(c):
                if c.get('r') == 'Z3':
                    c.set('t', 'e')
                    x.E.SubElement(c, x.Q + 'v').text = '#N/A'
            p.put(part, x.patch_cells(raw, transform=err))
        op = dict(op='insert_rows', sheet=self.sheet, index=1)
        out = self.roundtrip(source, [op], moved)
        self.assertEqual(x.verify(source, out, {'operations': [op]})['preexisting_error_cells'], 1)
        with self.assertRaisesRegex(ValueError, 'lỗi mới'):
            self.roundtrip(source, [op])


if __name__ == '__main__':
    unittest.main()
