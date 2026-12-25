"""Hồi quy mất nội dung hoặc sửa ngoài phạm vi trong thao tác XLSX cục bộ."""
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import excel


class ExcelIntegrityTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.source = Path(cls.tmp.name) / 'source.xlsx'
        subprocess.run([sys.executable, '-P', str(ROOT / 'office.py'), 'create', '--format', 'xlsx',
                        '--input', str(ROOT / 'native/examples/budget.xlsx.json'), '--output', str(cls.source)],
                       check=True, capture_output=True)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def package(self):
        p = excel.Package(self.source)
        self.addCleanup(p.close)
        return p, p.sheet('Ghi chú')

    def test_merge_refuses_values_and_formulas_outside_top_left(self):
        for value in (0, False, 'Giữ nguyên', {'formula': '1+1'}):
            with self.subTest(value=value):
                p, part = self.package()
                raw = excel.patch_cells(p.read(part), {'E2': 'Đầu', 'F2': value})
                p.put(part, raw)
                with self.assertRaisesRegex(ValueError, 'merge|Merge'):
                    excel.local_operation(p, {'op': 'merge', 'sheet': 'Ghi chú', 'range': 'E2:F2'})
                self.assertEqual(p.read(part), raw)

    def test_merge_refuses_subordinate_comment(self):
        p, part = self.package()
        excel.local_operation(p, {'op': 'comment', 'sheet': 'Ghi chú', 'cell': 'F2', 'text': 'Giữ ghi chú'})
        raw = p.read(part)
        with self.assertRaisesRegex(ValueError, 'merge|Merge'):
            excel.local_operation(p, {'op': 'merge', 'sheet': 'Ghi chú', 'range': 'E2:F2'})
        self.assertEqual(p.read(part), raw)

    def test_unmerge_refuses_partial_intersection(self):
        p, part = self.package()
        excel.local_operation(p, {'op': 'merge', 'sheet': 'Ghi chú', 'range': 'E2:F3'})
        raw = p.read(part)
        with self.assertRaisesRegex(ValueError, 'merge|Merge'):
            excel.local_operation(p, {'op': 'unmerge', 'sheet': 'Ghi chú', 'range': 'E2:E3'})
        self.assertEqual(p.read(part), raw)
        excel.local_operation(p, {'op': 'unmerge', 'sheet': 'Ghi chú', 'range': 'D1:G4'})
        self.assertIsNone(excel.get_element(p.read(part), 'mergeCells'))

    def test_merge_keeps_top_left_and_allows_styled_empty_cells(self):
        p, part = self.package()
        p.put(part, excel.patch_cells(p.read(part), {'E2': 'Đầu', 'F2': None}))
        excel.local_operation(p, {'op': 'merge', 'sheet': 'Ghi chú', 'range': 'E2:F2'})
        self.assertEqual(excel.get_element(p.read(part), 'mergeCells')[0].get('ref'), 'E2:F2')
        values = {address: value for address, value, *_ in excel.scan_cells(p, part)}
        self.assertEqual(values['E2'], 'Đầu')

    def test_formula_translation_respects_tokens_and_whole_ranges(self):
        cases = [
            ('=SUM(Table1[A1])+A1', '=SUM(Table1[A1])+B2'),
            ('=SUM(A:A,$B:C,1:1,$2:3)', '=SUM(B:B,$B:D,2:2,$2:4)'),
            ('=LOG10(A1)+Sheet1!Named+\'Q1\'!A1+"A1"', '=LOG10(B2)+Sheet1!Named+\'Q1\'!B2+"A1"'),
            ('=SUM(\'Q1:Q3\'!A:A)+[Book.xlsx]Sheet1!A1', '=SUM(\'Q1:Q3\'!B:B)+[Book.xlsx]Sheet1!B2'),
            ('SUM(a1,$b2,c$3)+XFE1', 'SUM(B2,$B3,D$3)+XFE1'),
        ]
        for formula, expected in cases:
            with self.subTest(formula=formula):
                self.assertEqual(excel.translate_formula(formula, 1, 1), expected)
        for formula, dx, dy in [('=XFD1', 1, 0), ('=A1048576', 0, 1), ('=XFD:XFD', 1, 0),
                                 ('=1048576:1048576', 0, 1), ('=A:A', -1, 0), ('=1:1', 0, -1)]:
            with self.subTest(formula=formula), self.assertRaises(ValueError):
                excel.translate_formula(formula, dx, dy)

    def test_alignment_keeps_xf_schema_order_and_existing_protection(self):
        p, _ = self.package()
        styles = excel.xml(p.read('xl/styles.xml'))
        base = styles.find(excel.Q + 'cellXfs')[0]
        for child in list(base):
            base.remove(child)
        base.append(excel.node('protection', {'locked': '0'}))
        base.append(excel.node('extLst'))
        p.put('xl/styles.xml', excel.dump(styles))
        for alignment in ({'horizontal': 'center'}, {'vertical': 'top'}):
            index = excel.style_index(p, {'base': 0, 'alignment': alignment})
            xf = excel.xml(p.read('xl/styles.xml')).find(excel.Q + 'cellXfs')[index]
            self.assertEqual([excel.E.QName(c).localname for c in xf],
                             ['alignment', 'protection', 'extLst'])
            self.assertEqual(xf.find(excel.Q + 'protection').get('locked'), '0')
            self.assertEqual(dict(xf.find(excel.Q + 'alignment').attrib), alignment)
