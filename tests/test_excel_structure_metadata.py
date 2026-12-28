"""Regression metadata cấu trúc với engine giả, không cần UNO."""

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


class ValidationErrorFormulaTests(unittest.TestCase):
    """Hồi quy E12/E13 bằng chuỗi tổng hợp, không cần native hoặc UNO."""

    def test_qualified_ref_rename_sheet(self):
        self.check_qualified_ref('rename_sheet')

    def test_qualified_ref_delete_sheet(self):
        self.check_qualified_ref('delete_sheet')

    def check_qualified_ref(self, kind):
        for owner, qualifier in (
            ('Data', 'Data'), ('Data', "'Data'"),
            ('Q1 Report', "'Q1 Report'"), ("Bob's Data", "'Bob''s Data'"),
            ('A!B', "'A!B'"), ('Data!#REF!', "'Data!#REF!'"),
        ):
            op = dict(op=kind, sheet=owner.swapcase(), name="New! 'Data'")
            expected = "'New! ''Data'''!#REF!" if kind == 'rename_sheet' else '#REF!'
            for prefix in ('', '='):
                for template in ('{}', 'IFERROR({},0)', '_xlfn.ANCHORARRAY({})'):
                    formula = prefix + template.format(qualifier + '!#REF!')
                    with self.subTest(kind=kind, formula=formula):
                        self.assertEqual(excel.map_validation_formula(formula, 'Summary', op),
                                         prefix + template.format(expected))

    def test_sheet_operations_preserve_other_tokens(self):
        for kind in ('rename_sheet', 'delete_sheet'):
            op = dict(op=kind, sheet='Data', name='NewData')
            mapped = "'NewData'!#REF!" if kind == 'rename_sheet' else '#REF!'
            address = "'NewData'!$A$2" if kind == 'rename_sheet' else '#REF!'
            cases = (
                ('Data!$A$2', address),
                ('#REF!', '#REF!'), ('A1', 'A1'), ('LocalName', 'LocalName'),
                ("'Other!Data'!#REF!", "'Other!Data'!#REF!"),
                ('Database!#REF!', 'Database!#REF!'),
                ('"Data!#REF!"', '"Data!#REF!"'),
                ('IFERROR(Data!#REF!,"Data!#REF!")',
                 'IFERROR(' + mapped + ',"Data!#REF!")'),
                ('IFERROR(Data!#REF!,IFERROR(Other!#REF!,Data!$A$2))',
                 'IFERROR(' + mapped + ',IFERROR(Other!#REF!,' + address + '))'),
            )
            for formula, expected in cases:
                with self.subTest(kind=kind, formula=formula):
                    self.assertEqual(excel.map_validation_formula(formula, 'Data', op), expected)

    def test_x14_existing_error_formula_tracks_sheet_operations(self):
        from editing import excel_x14 as x14
        for kind in ('rename_sheet', 'delete_sheet'):
            root = excel.node('extLst')
            wrapper = excel.E.SubElement(root, excel.Q + 'ext', uri='{test}')
            validations = excel.E.SubElement(wrapper, x14.XQ + 'dataValidations')
            rule = excel.E.SubElement(validations, x14.XQ + 'dataValidation')
            formula = excel.E.SubElement(rule, x14.MQ + 'f')
            formula.text = 'IFERROR(Data!#REF!,0)'
            excel.E.SubElement(rule, x14.MQ + 'sqref').text = 'B2'
            payload = dict(ext=root, base=[])
            x14.map_payload(payload, 'Summary', dict(op=kind, sheet='Data', name='NewData'))
            expected = "'NewData'!#REF!" if kind == 'rename_sheet' else '#REF!'
            with self.subTest(kind=kind):
                self.assertEqual(formula.text, 'IFERROR(' + expected + ',0)')


class StructureMetadataTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.root = Path(cls.tmp.name)
        cls.base = cls.root / 'base.xlsx'
        subprocess.run([sys.executable, '-P', str(ROOT / 'office.py'), 'create',
                        '--format', 'xlsx', '--input', str(ROOT / 'native/examples/budget.xlsx.json'),
                        '--output', str(cls.base)], check=True, capture_output=True)
        p = excel.Package(cls.base)
        cls.sheet, cls.other = list(p.sheets())[:2]
        # Các test metadata độc lập không giả lập việc engine dời dữ liệu chart.
        # Chart có fixture riêng bên dưới để kiểm tra nhận diện sau ánh xạ.
        for path in p.z.namelist():
            if path.startswith('xl/charts/chart') and path.endswith('.xml'):
                root = excel.xml(p.read(path))
                for ser in root.iter(excel.CHART_Q + 'ser'):
                    tx = ser.find(excel.CHART_Q + 'tx')
                    if tx is not None:
                        ser.remove(tx)
                p.put(path, excel.dump(root))
        p.save(cls.root / 'metadata-base.xlsx')
        p.close()
        cls.base = cls.root / 'metadata-base.xlsx'

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def source(self, ops):
        source = self.root / 'source.xlsx'
        p = excel.Package(self.base)
        try:
            for op in ops:
                excel.local_operation(p, {'sheet': self.sheet, **op})
            p.save(source)
        finally:
            p.close()
        return source

    def roundtrip(self, source, ops, damage=None):
        output = self.root / 'out.xlsx'

        def engine(command, **kwargs):
            req = json.loads(Path(command[-1]).read_text())
            p = excel.Package(req['source'])
            try:
                if damage:
                    damage(p)
                p.save(req['output'])
            finally:
                p.close()
            return subprocess.CompletedProcess(command, 0, '{"calculate_all": true}', '')

        with patch.object(excel, '_runtime', return_value=('unused', 'unused')):
            with patch.object(excel.subprocess, 'run', side_effect=engine):
                excel.run_uno(source, output, ops)
        return output

    def validations(self, path, name=None):
        p = excel.Package(path)
        try:
            vals = excel.get_element(p.read(p.sheet(name or self.sheet)), 'dataValidations')
            return [] if vals is None else [(v.get('sqref'), v.findtext(excel.Q + 'formula1'),
                                             v.findtext(excel.Q + 'formula2')) for v in vals]
        finally:
            p.close()

    def test_validation_insert_delete_batch_and_cross_sheet(self):
        source = self.source([
            dict(op='validation', range='B2:B8', formula1='$A$2:$A$8'),
            dict(op='validation', range='C2', type='whole', formula1='$A$8', formula2='10'),
            dict(op='validation', sheet=self.other, range='B2',
                 formula1="'" + self.sheet.replace("'", "''") + "'!$A$2:$A$8"),
        ])
        insert = dict(op='insert_rows', sheet=self.sheet, index=5)
        output = self.roundtrip(source, [insert])
        self.assertEqual(self.validations(output), [('B2:B9', '$A$2:$A$9', None),
                                                   ('C2', '$A$9', '10')])
        self.assertTrue(self.validations(output, self.other)[0][1].endswith('!$A$2:$A$9'))
        output = self.roundtrip(source, [insert, dict(op='delete_rows', sheet=self.sheet, index=5)])
        self.assertEqual(self.validations(output), self.validations(source))
        output = self.roundtrip(source, [dict(op='delete_rows', sheet=self.sheet, index=2, count=2)])
        self.assertEqual(self.validations(output), [('B2:B6', '$A$2:$A$6', None)])
        output = self.roundtrip(source, [dict(op='insert_columns', sheet=self.sheet, index=1)])
        self.assertEqual(self.validations(output)[0], ('C2:C8', '$B$2:$B$8', None))
        output = self.roundtrip(source, [dict(op='delete_columns', sheet=self.sheet, index=1)])
        self.assertEqual(self.validations(output)[0], ('A2:A8', '#REF!', None))

    def test_validation_move_split_and_fail_closed(self):
        source = self.source([dict(op='validation', range='B2:B8', formula1='"A,B"')])
        op = dict(op='move_rows', sheet=self.sheet, start=5, count=1, destination=30)
        output = self.roundtrip(source, [op])
        self.assertEqual(self.validations(output), [('B2:B4 B6:B8 B30', '"A,B"', None)])
        source = self.source([dict(op='validation', range='B2:B8', formula1='$A$2:$A$8')])
        with self.assertRaisesRegex(ValueError, 'vùng nguồn validation'):
            with patch.object(excel, '_runtime', side_effect=AssertionError('Không được chạy engine')):
                excel.run_uno(source, self.root / 'refused.xlsx', [op])
        with self.assertRaisesRegex(ValueError, 'vùng nguồn validation'):
            with patch.object(excel, '_runtime', side_effect=AssertionError('Không được chạy engine')):
                excel.run_uno(source, self.root / 'refused-contiguous.xlsx', [
                    dict(op='move_rows', sheet=self.sheet, start=2, count=1, destination=9)])
        source = self.source([dict(op='validation', range='B5', formula1='$A$5')])
        output = self.roundtrip(source, [op])
        self.assertEqual(self.validations(output), [('B30', '$A$30', None)])

    def test_validation_sheet_copy_rename_and_later_insert(self):
        source = self.source([dict(op='validation', range='B2',
                                  formula1="'" + self.sheet + "'!$A$2:$A$8")])
        p = excel.Package(source)
        try:
            state = excel.structural_metadata(p, [
                dict(op='copy_sheet', sheet=self.sheet, name="Bản ' sao"),
                dict(op='rename_sheet', sheet=self.sheet, name='Mới'),
                dict(op='insert_rows', sheet="Bản ' sao", index=5),
            ])
            formula = lambda name: state[name]['validations'][0].findtext(excel.Q + 'formula1')
            self.assertEqual(formula('Mới'), "'Mới'!$A$2:$A$8")
            self.assertEqual(formula("Bản ' sao"), "'Bản '' sao'!$A$2:$A$9")
        finally:
            p.close()

    def test_conditional_format_dxf_background_color(self):
        source = self.source([dict(op='conditional_format', range='B2:B8', formula='B2>0',
                                  style={'fill': 'FF0000'})])
        p = excel.Package(source)
        try:
            styles = excel.xml(p.read('xl/styles.xml'))
            pattern = styles.find(f'{excel.Q}dxfs/{excel.Q}dxf/{excel.Q}fill/{excel.Q}patternFill')
            self.assertEqual(pattern.find(excel.Q + 'bgColor').get('rgb'), 'FFFF0000')
            self.assertIsNone(pattern.find(excel.Q + 'fgColor'))
            self.assertIsNone(pattern.get('patternType'))
            self.assertTrue(any(f.find(f'{excel.Q}patternFill/{excel.Q}fgColor') is not None
                                and f.find(f'{excel.Q}patternFill/{excel.Q}fgColor').get('rgb') == 'FFFF0000'
                                for f in styles.find(excel.Q + 'fills')))
        finally:
            p.close()

    def test_conditional_format_creates_dxfs_before_stylesheet_successors(self):
        p = excel.Package(self.base)
        try:
            styles = excel.xml(p.read('xl/styles.xml'))
            existing = styles.find(excel.Q + 'dxfs')
            if existing is not None:
                styles.remove(existing)
            styles.append(excel.node('colors'))
            styles.append(excel.node('extLst'))
            p.put('xl/styles.xml', excel.dump(styles))
            excel.local_operation(p, dict(op='conditional_format', sheet=self.sheet,
                                          range='A1:A5', formula='A1>0', style={'fill': 'FF0000'}))
            styles = excel.xml(p.read('xl/styles.xml'))
            tags = [excel.E.QName(child).localname for child in styles]
            for successor in ('tableStyles', 'colors', 'extLst'):
                self.assertLess(tags.index('dxfs'), tags.index(successor))
            self.assertEqual(len(styles.findall(excel.Q + 'dxfs')), 1)
            self.assertEqual(styles.find(excel.Q + 'dxfs').get('count'), '1')
        finally:
            p.close()

    def test_print_settings_absolute_and_normalize_legacy_before_engine(self):
        source = self.source([dict(op='print_settings', area='A1:M10',
                                  repeat_rows='1:1', repeat_columns='A:A')])
        def names(p):
            return {n.get('name'): n.text for n in excel.xml(p.read('xl/workbook.xml')).findall(
                f'{excel.Q}definedNames/{excel.Q}definedName')}
        prefix = "'" + self.sheet + "'!"
        p = excel.Package(source)
        try:
            actual = names(p)
            self.assertEqual(actual['_xlnm.Print_Area'], prefix + '$A$1:$M$10')
            self.assertEqual(actual['_xlnm.Print_Titles'], prefix + '$1:$1,' + prefix + '$A:$A')
            root = excel.xml(p.read('xl/workbook.xml'))
            for n in root.findall(f'{excel.Q}definedNames/{excel.Q}definedName'):
                n.text = n.text.replace('$', '')
            p.put('xl/workbook.xml', excel.dump(root))
            p.save(self.root / 'legacy.xlsx')
        finally:
            p.close()
        def inspect_prepared(p):
            self.assertEqual(names(p), actual)
        output = self.roundtrip(self.root / 'legacy.xlsx', [
            dict(op='insert_rows', sheet=self.sheet, index=20)], inspect_prepared)
        p = excel.Package(output)
        try:
            self.assertEqual(names(p), actual)
        finally:
            p.close()
        self.assertEqual(excel.absolute_print_formula("'A,B''C'!A1:B2"), "'A,B''C'!$A$1:$B$2")

    def set_dimensions(self, p, rows, cols=None):
        part = p.sheet(self.sheet)
        root = excel.xml(p.read(part))
        data = root.find(excel.Q + 'sheetData')
        by_index = {int(row.get('r')): row for row in data}
        for index, attrs in rows.items():
            row = by_index.get(index)
            if row is None:
                row = excel.node('row', {'r': str(index)})
                data.append(row)
            for key in excel.ROW_DIMENSIONS:
                row.attrib.pop(key, None)
            row.attrib.update(attrs)
        data[:] = sorted(data, key=lambda row: int(row.get('r')))
        raw = excel.dump(root)
        if cols is not None:
            columns = excel.node('cols')
            for lo, hi, attrs in cols:
                columns.append(excel.node('col', {'min': str(lo), 'max': str(hi), **attrs}))
            raw = excel.set_element(raw, 'cols', columns)
        p.put(part, raw)

    def dimensions(self, path):
        p = excel.Package(path)
        try:
            return excel.dimension_metadata(p.read(p.sheet(self.sheet)))
        finally:
            p.close()

    def test_dimensions_restore_unrelated_and_keep_inserted_engine_values(self):
        source = self.source([])
        p = excel.Package(source)
        original = {3: {'ht': '76.5', 'customHeight': '0', 'hidden': '1', 'outlineLevel': '2'},
                    9: {'ht': '24', 'customHeight': '0'}, 12: {'ht': '102'}}
        try:
            self.set_dimensions(p, original, [(2, 4, {'width': '22.25', 'hidden': '1',
                                                      'customWidth': '0', 'outlineLevel': '1'})])
            p.save(self.root / 'dimensions.xlsx')
        finally:
            p.close()
        source = self.root / 'dimensions.xlsx'
        def damage(p):
            self.set_dimensions(p, {2: {'ht': '33', 'customHeight': '1'},
                                     4: {'ht': '68.65'}, 10: {'ht': '91'},
                                     13: {'ht': '79.85'}, 20: {'ht': '999'}},
                                [(1, 8, {'width': '9.5', 'customWidth': '1'})])
        output = self.roundtrip(source, [dict(op='insert_rows', sheet=self.sheet, index=2),
                                         dict(op='insert_columns', sheet=self.sheet, index=3)], damage)
        state = self.dimensions(output)
        for index, attrs in original.items():
            self.assertEqual(state['rows'][index + 1], attrs)
        self.assertEqual(state['rows'][2], {'ht': '33', 'customHeight': '1'})
        self.assertNotIn(20, state['rows'])
        for index in (2, 4, 5):
            self.assertEqual(state['columns'][index]['width'], '22.25')
            self.assertEqual(state['columns'][index]['hidden'], '1')
        self.assertEqual(state['columns'][3]['width'], '9.5')
        self.assertNotIn(1, state['columns'])
        output = self.roundtrip(source, [dict(op='insert_rows', sheet=self.sheet, index=2),
                                         dict(op='delete_rows', sheet=self.sheet, index=2)])
        self.assertEqual(self.dimensions(output)['rows'], self.dimensions(source)['rows'])
        output = self.roundtrip(source, [dict(op='delete_rows', sheet=self.sheet, index=3),
                                         dict(op='delete_columns', sheet=self.sheet, index=3)])
        self.assertNotIn(3, self.dimensions(output)['rows'])
        self.assertEqual(self.dimensions(output)['rows'][8], original[9])
        self.assertEqual(set(self.dimensions(output)['columns']), {2, 3})

    def test_chart_literal_series_restored_after_insert_and_ambiguity_refused(self):
        source = self.source([])
        p = excel.Package(source)
        try:
            # Dùng chart thật từ fixture của bộ kiểm, không cần engine UNO.
            import check_excel_structure as checker
            import time
            checker.DEADLINE = time.monotonic() + 30
            folder = self.root / 'literal-chart'
            folder.mkdir(exist_ok=True)
            fixture = checker.fixture(folder)
        finally:
            p.close()
        p = excel.Package(fixture)
        try:
            part = p.sheet('Data')
            path = excel.chart_parts(p, part)[0]
            root = excel.xml(p.read(path))
            series = next(root.iter(excel.CHART_Q + 'ser'))
            tx = series.find(excel.CHART_Q + 'tx')
            if tx is None:
                tx = excel.E.Element(excel.CHART_Q + 'tx')
                series.insert(2, tx)
            tx[:] = []
            excel.E.SubElement(tx, excel.CHART_Q + 'v').text = 'Amount'
            p.put(path, excel.dump(root))
            p.save(self.root / 'literal.xlsx')
        finally:
            p.close()
        op = dict(op='insert_columns', sheet='Data', index=1)
        def damage(p):
            # Engine giả phải dời cả note theo cột; chốt metadata kiểm tra vị trí này.
            for comment_part in excel.related_parts(p, p.sheet('Data'), 'comments'):
                comments = excel.xml(p.read(comment_part))
                for comment in comments.findall(f'{excel.Q}commentList/{excel.Q}comment'):
                    comment.set('ref', excel.map_reference(comment.get('ref'), op)[0])
                p.put(comment_part, excel.dump(comments))
            path = excel.chart_parts(p, p.sheet('Data'))[0]
            root = excel.xml(p.read(path))
            for ser in root.iter(excel.CHART_Q + 'ser'):
                tx = ser.find(excel.CHART_Q + 'tx')
                for f in ser.iter(excel.CHART_Q + 'f'):
                    f.text = excel.map_validation_formula(f.text, 'Data', op)
                if tx is not None and tx.find(excel.CHART_Q + 'v') is not None:
                    tx[:] = []
                    ref = excel.E.SubElement(tx, excel.CHART_Q + 'strRef')
                    excel.E.SubElement(ref, excel.CHART_Q + 'f').text = 'Data!$B$1'
            p.put(path, excel.dump(root))
        output = self.roundtrip(self.root / 'literal.xlsx', [op], damage)
        p = excel.Package(output)
        try:
            chart = excel.chart_metadata(p, p.sheet('Data'))[0]
            self.assertEqual(chart[0]['literal'], 'Amount')
        finally:
            p.close()
        def unmatched(p):
            damage(p)
            path = excel.chart_parts(p, p.sheet('Data'))[0]
            root = excel.xml(p.read(path))
            for ser in root.iter(excel.CHART_Q + 'ser'):
                for f in ser.iter(excel.CHART_Q + 'f'):
                    f.text = 'Data!$X$90:$X$99'
            p.put(path, excel.dump(root))
        with self.assertRaisesRegex(ValueError, 'duy nhất chart'):
            self.roundtrip(self.root / 'literal.xlsx', [op], unmatched)
        def ambiguous(p):
            damage(p)
            drawing = excel.related_parts(p, p.sheet('Data'), 'drawing')[0]
            path, rels = excel.sheet_relationships(p, drawing)
            target = next(r.get('Target') for r in rels if r.get('Type') == excel.REL + '/chart')
            excel.E.SubElement(rels, '{' + excel.PKG + '}Relationship', Id='duplicateChart',
                               Type=excel.REL + '/chart', Target=target)
            p.put(path, excel.dump(rels))
        with self.assertRaisesRegex(ValueError, 'duy nhất chart'):
            self.roundtrip(self.root / 'literal.xlsx', [op], ambiguous)

    def test_added_builtin_names_removed_hidden_or_visible(self):
        source = self.source([dict(op='defined_name', name='Excel_BuiltIn_Existing', formula='42'),
                              dict(op='print_settings', repeat_rows='1:1')])
        def damage(p):
            root = excel.xml(p.read('xl/workbook.xml'))
            names = root.find(excel.Q + 'definedNames')
            for suffix, hidden in [('Print_Titles', '1'), ('Print_Area', '0')]:
                name = excel.E.SubElement(names, excel.Q + 'definedName',
                                         name='Excel_BuiltIn_' + suffix, hidden=hidden)
                name.text = '42'
            p.put('xl/workbook.xml', excel.dump(root))
        output = self.roundtrip(source, [dict(op='delete_rows', sheet=self.sheet, index=5)], damage)
        p = excel.Package(output)
        try:
            self.assertEqual(excel.builtin_names(p), {'Excel_BuiltIn_Existing'})
            names = excel.xml(p.read('xl/workbook.xml')).find(excel.Q + 'definedNames')
            self.assertTrue(any(n.get('name') == '_xlnm.Print_Titles' for n in names))
        finally:
            p.close()

    def test_delete_tail_dimensions_removed_without_dropping_data(self):
        source = self.source([])
        def damage(p):
            self.set_dimensions(p, {1048576: {'ht': '12.8'}, 1048575: {'ht': '12.8'}},
                                [(16383, 16384, {'width': '9.5', 'customWidth': '1'})])
            part = p.sheet(self.sheet)
            root = excel.xml(p.read(part))
            row = root.find(f"{excel.Q}sheetData/{excel.Q}row[@r='1048575']")
            cell = excel.E.SubElement(row, excel.Q + 'c', r='A1048575')
            excel.E.SubElement(cell, excel.Q + 'v').text = '42'
            p.put(part, excel.dump(root))
        output = self.roundtrip(source, [
            dict(op='delete_rows', sheet=self.sheet, index=5, count=2),
            dict(op='delete_columns', sheet=self.sheet, index=5, count=2)], damage)
        p = excel.Package(output)
        try:
            root = excel.xml(p.read(p.sheet(self.sheet)))
            self.assertIsNone(root.find(f"{excel.Q}sheetData/{excel.Q}row[@r='1048576']"))
            row = root.find(f"{excel.Q}sheetData/{excel.Q}row[@r='1048575']")
            self.assertEqual(row.attrib, {'r': '1048575'})
            self.assertEqual(row.findtext(f'{excel.Q}c/{excel.Q}v'), '42')
            state = excel.dimension_metadata(p.read(p.sheet(self.sheet)))
            self.assertNotIn(16384, state['columns'])
            self.assertNotIn(16383, state['columns'])
        finally:
            p.close()

    def test_move_dimensions_to_destination_reset_source_and_batch(self):
        source = self.source([])
        p = excel.Package(source)
        rows = {5: {'ht': '27', 'customHeight': '1', 'hidden': '1', 'outlineLevel': '2'},
                6: {'ht': '44', 'hidden': '0'}, 30: {'ht': '99', 'hidden': '1'}}
        columns = [(5, 6, {'width': '22.5', 'hidden': '1', 'outlineLevel': '2'}),
                   (30, 31, {'width': '99', 'hidden': '0'})]
        try:
            self.set_dimensions(p, rows, columns)
            p.save(self.root / 'move-dimensions.xlsx')
        finally:
            p.close()
        source = self.root / 'move-dimensions.xlsx'
        output = self.roundtrip(source, [
            dict(op='move_rows', sheet=self.sheet, start=5, count=2, destination=30),
            dict(op='move_columns', sheet=self.sheet, start=5, count=2, destination=30),
            dict(op='insert_rows', sheet=self.sheet, index=10),
            dict(op='insert_columns', sheet=self.sheet, index=10),
        ])
        state = self.dimensions(output)
        self.assertEqual(state['rows'][31], rows[5])
        self.assertEqual(state['rows'][32], rows[6])
        for index in (5, 6):
            self.assertNotIn(index, state['rows'])
            self.assertNotIn(index, state['columns'])
        for index in (31, 32):
            self.assertEqual(state['columns'][index], columns[0][2])
        # Chiều ngược lại cũng phải chuyển hidden/outline và xóa nguồn cũ.
        output = self.roundtrip(source, [
            dict(op='move_rows', sheet=self.sheet, start=30, count=1, destination=2),
            dict(op='move_columns', sheet=self.sheet, start=30, count=2, destination=2),
        ])
        state = self.dimensions(output)
        self.assertEqual(state['rows'][2], rows[30])
        self.assertNotIn(30, state['rows'])
        self.assertEqual(state['columns'][2], columns[1][2])
        self.assertNotIn(30, state['columns'])
        self.assertNotIn(31, state['columns'])

    def test_hyperlinks_restored_blank_range_and_relationship_collision(self):
        source = self.source([dict(op='hyperlink', cell='Z99', target='https://example.com'),
                              dict(op='hyperlink', cell='B2', target='#A1')])
        p = excel.Package(source)
        try:
            part = p.sheet(self.sheet)
            links = excel.get_element(p.read(part), 'hyperlinks')
            links[0].set('ref', 'Z99:Z101')
            links[0].set('display', 'Giữ')
            links[0].set('tooltip', 'Nguyên văn')
            p.put(part, excel.set_element(p.read(part), 'hyperlinks', links))
            p.save(self.root / 'links.xlsx')
        finally:
            p.close()
        def damage(p):
            part = p.sheet(self.sheet)
            p.put(part, excel.set_element(p.read(part), 'hyperlinks', None))
            path, rels = excel.sheet_relationships(p, part)
            for rel in list(rels):
                if rel.get('Type') == excel.REL + '/hyperlink':
                    rels.remove(rel)
            excel.E.SubElement(rels, '{' + excel.PKG + '}Relationship',
                               Id='rId1', Type=excel.REL + '/drawing', Target='../drawings/drawing9.xml')
            p.put(path, excel.dump(rels))
        output = self.roundtrip(self.root / 'links.xlsx', [
            dict(op='insert_rows', sheet=self.sheet, index=5),
            dict(op='move_rows', sheet=self.sheet, start=101, count=1, destination=30)], damage)
        p = excel.Package(output)
        try:
            links = excel.hyperlink_metadata(p, p.sheet(self.sheet))
            self.assertEqual([l.get('ref') for l, _ in links], ['Z30', 'Z100', 'Z102', 'B2'])
            for link, target in links[:3]:
                self.assertEqual((link.get('display'), link.get('tooltip')), ('Giữ', 'Nguyên văn'))
                self.assertEqual((target['Target'], target['TargetMode']), ('https://example.com', 'External'))
                self.assertNotEqual(target['Id'], 'rId1')
            self.assertEqual(links[-1][0].get('location'), 'A1')
        finally:
            p.close()
        # Copy/rename/delete phải chụp và phục hồi relationship độc lập.
        def sheets_damage(p):
            workbook = excel.xml(p.read('xl/workbook.xml'))
            for sheet in workbook.find(excel.Q + 'sheets'):
                if sheet.get('name') == self.sheet:
                    sheet.set('name', 'Copy')
            p.put('xl/workbook.xml', excel.dump(workbook))
        output = self.roundtrip(self.root / 'links.xlsx', [
            dict(op='copy_sheet', sheet=self.sheet, name='Copy'),
            dict(op='rename_sheet', sheet=self.sheet, name='Renamed'),
            dict(op='delete_sheet', sheet='Renamed'),
            dict(op='delete_rows', sheet='Copy', index=99, count=3)], sheets_damage)
        p = excel.Package(output)
        try:
            self.assertEqual([l.get('ref') for l, _ in excel.hyperlink_metadata(p, p.sheet('Copy'))], ['B2'])
        finally:
            p.close()

    def test_comment_authors_restored_only_for_matching_mapped_text(self):
        source = self.source([])
        p = excel.Package(source)
        try:
            part = p.sheet(self.sheet)
            path, rels = excel.sheet_relationships(p, part)
            excel.E.SubElement(rels, '{' + excel.PKG + '}Relationship', Id='commentTest',
                               Type=excel.REL + '/comments', Target='../comments/comment-test.xml')
            p.put(path, excel.dump(rels))
            p.put('xl/comments/comment-test.xml', (
                '<comments xmlns="' + excel.NS + '"><authors><author>Minh</author><author>Lan</author>'
                '</authors><commentList><comment ref="A5" authorId="0"><text><t>Xin chào</t></text></comment>'
                '<comment ref="B5" authorId="1"><text><t>Khác</t></text></comment>'
                '<comment ref="C2" authorId="1"><text><t>Xóa</t></text></comment></commentList></comments>'
            ).encode())
            p.save(self.root / 'comments.xlsx')
        finally:
            p.close()
        def damage(p):
            path = 'xl/comments/comment-test.xml'
            root = excel.xml(p.read(path))
            for author in root.find(excel.Q + 'authors'):
                author.text = 'Unknown Author'
            comments = root.find(excel.Q + 'commentList')
            comments.remove(comments[-1])
            for comment in comments:
                comment.set('ref', comment.get('ref')[0] + '30')
            comments[0].find(f'{excel.Q}text/{excel.Q}t').text = ' Xin  chào\n'
            comments[1].find(f'{excel.Q}text/{excel.Q}t').text = ' Khác\n'
            p.put(path, excel.dump(root))
        output = self.roundtrip(self.root / 'comments.xlsx', [
            dict(op='delete_rows', sheet=self.sheet, index=2),
            dict(op='move_rows', sheet=self.sheet, start=4, count=1, destination=30)], damage)
        p = excel.Package(output)
        try:
            comments = excel.comment_metadata(p, p.sheet(self.sheet))
            self.assertEqual(comments['A30'], ('Xinchào', 'Minh'))
            self.assertEqual(comments['B30'], ('Khác', 'Lan'))
            self.assertNotIn('C2', comments)
        finally:
            p.close()
        def changed_text(p):
            damage(p)
            path = 'xl/comments/comment-test.xml'
            root = excel.xml(p.read(path))
            root.find(f'{excel.Q}commentList')[1].find(f'{excel.Q}text/{excel.Q}t').text = 'Đã đổi'
            p.put(path, excel.dump(root))
        with self.assertRaisesRegex(ValueError, 'đổi nội dung legacy comment'):
            self.roundtrip(self.root / 'comments.xlsx', [
                dict(op='delete_rows', sheet=self.sheet, index=2),
                dict(op='move_rows', sheet=self.sheet, start=4, count=1, destination=30)], changed_text)

    def test_invalid_hyperlink_refused(self):
        for ref in ('A:A', 'bad', 'XFE1'):
            source = self.source([dict(op='hyperlink', cell='A1', target='#A1')])
            p = excel.Package(source)
            try:
                part = p.sheet(self.sheet)
                links = excel.get_element(p.read(part), 'hyperlinks')
                links[0].set('ref', ref)
                p.put(part, excel.set_element(p.read(part), 'hyperlinks', links))
                p.save(self.root / 'invalid-link.xlsx')
            finally:
                p.close()
            with patch.object(excel, '_runtime', side_effect=AssertionError('Không được chạy engine')):
                with self.assertRaises(ValueError):
                    excel.run_uno(self.root / 'invalid-link.xlsx', self.root / 'refused.xlsx', [
                        dict(op='insert_rows', sheet=self.sheet, index=5)])

    def test_missing_mapped_comment_refused_instead_of_silent_loss(self):
        source = self.source([dict(op='comment', cell='Z99', text='Giữ note', author='QA')])
        def missing_note(p):
            for path in excel.related_parts(p, p.sheet(self.sheet), 'comments'):
                root = excel.xml(p.read(path))
                comments = root.find(excel.Q + 'commentList')
                comments[:] = []
                p.put(path, excel.dump(root))
        def missing_relationship(p):
            path, rels = excel.sheet_relationships(p, p.sheet(self.sheet))
            for rel in list(rels):
                if rel.get('Type') == excel.REL + '/comments':
                    rels.remove(rel)
            p.put(path, excel.dump(rels))
        for damage in (missing_note, missing_relationship):
            with self.subTest(damage=damage.__name__):
                with self.assertRaisesRegex(ValueError, 'mất.*comment'):
                    self.roundtrip(source, [dict(op='insert_rows', sheet=self.sheet, index=100)], damage)
        # Note bị xóa theo yêu cầu không được báo mất nhầm.
        self.roundtrip(source, [dict(op='delete_rows', sheet=self.sheet, index=99)], missing_note)

    def test_chart_signature_preserves_dollar_and_bang_in_sheet_names(self):
        series = lambda formula: [dict(kind=excel.CHART_Q + 'barChart', formulas=[formula], literal='Tên')]
        self.assertEqual(excel.chart_signature(series("'A$B'!$C$2:$C$4")),
                         excel.chart_signature(series("'A$B'!C2:C4")))
        self.assertNotEqual(excel.chart_signature(series("'A$B'!$C$2:$C$4")),
                            excel.chart_signature(series('AB!C2:C4')))
        self.assertNotEqual(excel.chart_signature(series("'A!B'!$C$2")),
                            excel.chart_signature(series("'A'!B!C2")))

    def test_chart_restore_refuses_dollar_sheet_collision(self):
        p = excel.Package(self.base)
        try:
            part = p.sheet(self.sheet)
            saved = excel.chart_metadata(p, part)
            self.assertTrue(saved[0][0]['formulas'])
            for series in saved[0]:
                formulas = []
                for formula in series['formulas']:
                    qualifier, _, ref = formula.rpartition('!')
                    name = qualifier[1:-1].replace("''", "'") if qualifier.startswith("'") else qualifier
                    formulas.append("'" + (name + '$').replace("'", "''") + "'!" + ref)
                series['formulas'] = formulas
            saved[0][0]['literal'] = 'Giữ tên gốc'
            paths = excel.chart_parts(p, part)
            before = {path: p.read(path) for path in paths}
            with self.assertRaisesRegex(ValueError, 'duy nhất chart'):
                excel.restore_chart_literals(p, part, saved)
            self.assertEqual(before, {path: p.read(path) for path in paths})
        finally:
            p.close()

    def test_recalc_and_unmappable_names_are_not_refused(self):
        whole = [dict(op='validation', range='B2:B8', formula1='$A:$A')]
        insert = dict(op='insert_rows', sheet=self.sheet, index=5)
        output = self.roundtrip(self.source(whole), [insert])
        self.assertEqual(self.validations(output), [('B2:B9', '$A:$A', None)])
        # Tính lại chỉ lấy cache nên link ở ô trống trong file gốc không bị ảnh hưởng.
        self.roundtrip(self.source([dict(op='hyperlink', cell='Z99', target='#A1')]), None)
        for formula in ('#REF!', "OFFSET('" + self.sheet + "'!$A$1,0,0,5,5)"):
            with self.subTest(formula=formula):
                source = self.source([dict(op='defined_name', name='_xlnm.Print_Area', formula=formula)])
                self.roundtrip(source, [insert])

    def test_structure_checker_oracle_controls(self):
        import copy
        import time
        import check_excel_structure as checker

        checker.DEADLINE = time.monotonic() + 30
        folder = self.root / 'checker'
        folder.mkdir(exist_ok=True)
        source = checker.fixture(folder)
        before = checker.snapshot(source)
        self.assertTrue(before['sheets']['Data']['charts'][0][1])
        p = excel.Package(source)
        try:
            part = p.sheet('Data')
            root = excel.xml(p.read(part))
            vals = root.find(excel.Q + 'dataValidations')
            vals[0].attrib.pop('operator', None)
            data = root.find(excel.Q + 'sheetData')
            default_height = root.find(excel.Q + 'sheetFormatPr').get('defaultRowHeight')
            data.append(excel.node('row', {'r': '100', 'ht': default_height, 'customHeight': '1'}))
            p.put(part, excel.dump(root))
            cp = next(n for n in p.z.namelist() if n.startswith('xl/charts/chart') and n.endswith('.xml'))
            chart = excel.xml(p.read(cp))
            chart_ns = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
            axis = next(chart.iter(chart_ns + 'catAx'))
            axis.append(excel.E.Element(chart_ns + 'title'))
            p.put(cp, excel.dump(chart))
            p.save(folder / 'normalized.xlsx')
            p.close()
            p = excel.Package(folder / 'normalized.xlsx')
            formulas = list(chart.iter(chart_ns + 'f'))
            self.assertTrue(formulas)
            formulas[-1].text = "'Data'!$U$21:$U$23"
            p.put(cp, excel.dump(chart))
            p.save(folder / 'changed-chart.xlsx')
        finally:
            p.close()
        self.assertEqual(checker.differences(before, checker.snapshot(folder / 'normalized.xlsx')), [])
        self.assertEqual(checker.differences(before, checker.snapshot(folder / 'changed-chart.xlsx')), ['charts'])
        a, b = copy.deepcopy(before), copy.deepcopy(before)
        a['sheets']['Data']['validation'][0][0] = 'F2:F4 F6:F8 F30'
        b['sheets']['Data']['validation'][0][0] = 'F30 F6:F7 F8 F2:F4'
        self.assertEqual(checker.differences(a, b), [])
        val = b['sheets']['Data']['validation'][0]
        b['sheets']['Data']['validation'] = [[ref, *val[1:]] for ref in ('F30', 'F6:F8', 'F2:F4')]
        self.assertEqual(checker.differences(a, b), [])
        b['sheets']['Data']['validation'] = [val]
        b['sheets']['Data']['validation'][0][0] = 'F30 F6:F7 F2:F4'
        self.assertEqual(checker.differences(a, b), ['validation'])
        move = dict(op='move_rows', sheet='Data', start=5, count=1, destination=30)
        self.assertEqual(checker.validation_region('F2:F8', move), 'F2:F4 F30:F30 F6:F8')
        self.assertEqual(checker.validation_region('A1:XFD1048576'),
                         ((1, 16384, ((1, 1048576),)),))

    def test_checker_empty_link_literal_chart_and_deleted_titles(self):
        import copy
        import time
        import check_excel_structure as checker
        checker.DEADLINE = time.monotonic() + 30
        folder = self.root / 'checker-t11'
        folder.mkdir(exist_ok=True)
        source = checker.fixture(folder)
        before = checker.snapshot(source)
        self.assertIn('"Amount"', before['sheets']['Data']['charts'][0][1])
        modeled = checker.model(before, dict(op='insert_columns', sheet='Data', index=1))
        self.assertEqual(modeled['sheets']['Data']['links']['H2'][0],
                         before['sheets']['Data']['links']['G2'][0])
        def damage(p):
            part = p.sheet('Data')
            root = excel.xml(p.read(part))
            row = root.find(f'{excel.Q}sheetData/{excel.Q}row')
            cell = excel.E.SubElement(row, excel.Q + 'c', r='Z1', t='inlineStr')
            inline = excel.E.SubElement(cell, excel.Q + 'is')
            excel.E.SubElement(inline, excel.Q + 't').text = ''
            p.put(part, excel.dump(root))
            path = excel.chart_parts(p, part)[0]
            root = excel.xml(p.read(path))
            for ser in root.iter(excel.CHART_Q + 'ser'):
                tx = ser.find(excel.CHART_Q + 'tx')
                if tx is not None and tx.find(excel.CHART_Q + 'v') is not None:
                    tx[:] = []
                    ref = excel.E.SubElement(tx, excel.CHART_Q + 'strRef')
                    excel.E.SubElement(ref, excel.CHART_Q + 'f').text = '"Amount"'
            p.put(path, excel.dump(root))
        output = self.roundtrip(source, None, damage)
        self.assertEqual(checker.differences(before, checker.snapshot(output)), [])
        deleted = checker.model(before, dict(op='delete_rows', sheet='Data', index=1))
        for title in (None, '$1:$1'):
            actual = copy.deepcopy(deleted)
            actual['sheets']['Data']['titles'][0] = title
            self.assertEqual(checker.differences(deleted, actual), [])
        actual['sheets']['Data']['titles'][0] = '$2:$2'
        self.assertEqual(checker.differences(deleted, actual), ['titles'])

    def test_move_cross_sheet_relative_validation_refused(self):
        source = self.source([dict(op='validation', range='B5:B8',
                                  formula1="'" + self.other + "'!A5")])
        with patch.object(excel, '_runtime', side_effect=AssertionError('Không được chạy engine')):
            with self.assertRaisesRegex(ValueError, 'validation tương đối'):
                excel.run_uno(source, self.root / 'relative-refused.xlsx', [
                    dict(op='move_rows', sheet=self.sheet, start=5, count=1, destination=30)])

    def test_new_sheet_followed_by_copy_rename_and_insert(self):
        p = excel.Package(self.base)
        try:
            state = excel.structural_metadata(p, [
                dict(op='add_sheet', name='New'),
                dict(op='copy_sheet', sheet='New', name='Copy'),
                dict(op='rename_sheet', sheet='New', name='Renamed'),
                dict(op='insert_rows', sheet='Copy', index=2),
                dict(op='delete_sheet', sheet='Renamed'),
            ])
            self.assertIn('Copy', state)
            self.assertNotIn('Renamed', state)
            self.assertEqual(state['Copy']['original_rows'], [])
            self.assertFalse(state['Copy']['preserve_format'])
        finally:
            p.close()

    def test_move_inserted_rows_in_batch_refused_before_engine(self):
        with patch.object(excel, '_runtime', side_effect=AssertionError('Không được chạy engine')):
            with self.assertRaisesRegex(ValueError, 'vừa tạo trong cùng batch'):
                excel.run_uno(self.base, self.root / 'new-row-refused.xlsx', [
                    dict(op='insert_rows', sheet=self.sheet, index=2),
                    dict(op='move_rows', sheet=self.sheet, start=2, count=1, destination=30)])

    def test_axis_interval_boundaries_and_overflow(self):
        self.assertEqual(excel.map_validation_formula('$a$2:$a$8', self.sheet,
                         dict(op='insert_rows', sheet=self.sheet, index=5)), '$A$2:$A$9')
        for axis in ('rows', 'columns'):
            self.assertEqual(excel.map_axis(2, 8, dict(op='insert_' + axis, index=5)), [(2, 9)])
            self.assertEqual(excel.map_axis(2, 8, dict(op='delete_' + axis, index=1, count=8)), [])
            self.assertEqual(excel.map_axis(2, 8, dict(op='move_' + axis, start=5, count=1,
                                                      destination=30)), [(2, 4), (6, 8), (30, 30)])
        with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
            excel.map_axis(1048576, 1048576, dict(op='insert_rows', index=1))

    def test_insert_clips_dimensions_at_sheet_edge_without_rejecting_full_width(self):
        raw = (f'<worksheet xmlns="{excel.NS}"><cols>'
               '<col min="1" max="16384" width="10" customWidth="1"/></cols>'
               '<sheetData><row r="1048576" ht="24"/></sheetData></worksheet>').encode()
        state = excel.dimension_metadata(raw)
        excel.map_dimensions(state, dict(op='insert_columns', index=2))
        self.assertEqual(len(state['columns']), 16383)
        self.assertNotIn(2, state['columns'])
        self.assertEqual(state['columns'][16384]['width'], '10')
        excel.map_dimensions(state, dict(op='insert_rows', index=2))
        self.assertEqual(state['rows'], {})
        restored = excel.xml(excel.restore_dimensions(raw, state))
        columns = restored.find(excel.Q + 'cols')
        self.assertTrue(all(int(c.get('max')) <= 16384 for c in columns))
        # Biên tham chiếu dữ liệu vẫn phải được chặn, không cắt âm thầm.
        with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
            excel.map_reference('XFD1', dict(op='insert_columns', index=2))


if __name__ == '__main__':
    unittest.main()
