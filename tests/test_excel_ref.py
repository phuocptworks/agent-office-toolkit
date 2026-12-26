"""Lỗi tham chiếu và biên sheet với dữ liệu giả, không cần LibreOffice."""
import json
import re
import subprocess
import sys
from pathlib import Path
from unittest.mock import patch
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from editing import excel as x, excel_ref as r, excel_x14 as ext
import test_excel_structure_metadata as fixtures


class ReferenceTests(unittest.TestCase):
    setUpClass = classmethod(fixtures.StructureMetadataTests.setUpClass.__func__)
    tearDownClass = classmethod(fixtures.StructureMetadataTests.tearDownClass.__func__)
    roundtrip = fixtures.StructureMetadataTests.roundtrip

    def source(self, cells, names=(), prefix=False):
        p = x.Package(self.base)
        root = x.node('worksheet')
        data = x.E.SubElement(root, x.Q + 'sheetData')
        rows = {}
        for address, formula, typ, value, attrs in cells:
            row = x.coord(address)[1]
            if row not in rows:
                rows[row] = x.E.SubElement(data, x.Q + 'row', r=str(row))
            c = x.E.SubElement(rows[row], x.Q + 'c', r=address)
            if typ:
                c.set('t', typ)
            if formula is not None:
                x.E.SubElement(c, x.Q + 'f', **attrs).text = formula
            if value is not None:
                x.E.SubElement(c, x.Q + 'v').text = str(value)
        raw = x.dump(root)
        if prefix:
            raw = raw.replace(b'xmlns="', b'xmlns:s="', 1)
            raw = re.sub(rb'<(/?)(worksheet|sheetData|row|c|f|v)\b', rb'<\1s:\2', raw)
        p.put(p.sheet(self.sheet), raw)
        wb = x.xml(p.read('xl/workbook.xml'))
        old = wb.find(x.Q + 'definedNames')
        if old is not None:
            wb.remove(old)
        if names:
            parent = x.E.SubElement(wb, x.Q + 'definedNames')
            for attrs, text in names:
                x.E.SubElement(parent, x.Q + 'definedName', **attrs).text = text
        p.put('xl/workbook.xml', x.dump(wb))
        source = self.root / 'refs.xlsx'
        p.save(source)
        p.close()
        return source

    def patch_sheet(self, source, old, new):
        p = x.Package(source)
        part = p.sheet(self.sheet)
        raw = p.read(part)
        self.assertIn(old, raw)
        p.put(part, raw.replace(old, new))
        output = self.root / 'patched-refs.xlsx'
        p.save(output)
        p.close()
        return output

    def test_edge_row_with_locally_declared_prefix_refused_before_engine(self):
        source = self.source([('A1048576', None, None, 7, {})], prefix=True)
        local = f'xmlns:a="{x.NS}"'.encode()
        source = self.patch_sheet(source, b'<s:row r="1048576"><s:c r="A1048576"><s:v>7</s:v></s:c></s:row>',
                                  b'<a:row ' + local + b' r="1048576"><a:c r="A1048576"><a:v>7</a:v></a:c></a:row>')
        with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
            with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
                x.run_uno(source, self.root / 'no.xlsx', [dict(op='insert_rows', sheet=self.sheet, index=1)])

    def test_cdata_formula_is_qualified_for_engine(self):
        for prefix in (False, True):
            tag = b's:f' if prefix else b'f'
            for body in (b'<![CDATA[ERROR.TYPE(#REF!)]]>', b'ERROR.TYPE(<![CDATA[#REF!]]>)'):
                with self.subTest(prefix=prefix, body=body):
                    source = self.source([('Z1', 'MARK', None, 4, {})], prefix=prefix)
                    source = self.patch_sheet(source, b'>MARK</' + tag, b'>' + body + b'</' + tag)
                    p = x.Package(source)
                    try:
                        self.assertTrue(r.prepare(p))
                        formula = next(f for _, _, f, _, _ in x.scan_cells(p, p.sheet(self.sheet)))
                        self.assertEqual(formula, "ERROR.TYPE('" + self.sheet.replace("'", "''") + "'!#REF!)")
                    finally:
                        p.close()

    def test_whole_column_and_row_leftovers_act_like_cell_leftovers(self):
        for leftover in ('A:B', '$1:$5', '$A:$B', '1:5', 'A1:B2'):
            with self.subTest(leftover=leftover):
                formula = 'ERROR.TYPE(#REF!' + leftover + ')'
                self.assertTrue(r.surviving_address(formula))
                self.assertEqual(r.qualify(formula, 'Test'), "ERROR.TYPE('Test'!#REF!)")
                self.assertTrue(r.risky('ROWS(#REF!' + leftover + ')'))
                source = self.source([('Z1', formula, None, 4, {})])
                with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
                    with self.assertRaisesRegex(ValueError, '#REF!A1'):
                        x.run_uno(source, self.root / 'no.xlsx',
                                  [dict(op='insert_rows', sheet=self.sheet, index=1)])

    def test_formulas_the_tokenizer_cannot_parse_are_accepted_with_equal_cache(self):
        q = "'Test'!#REF!"
        cases = {
            'IFERROR(SUM(A1:#REF!),0)': f'IFERROR(SUM(A1:{q}),0)',
            'SUM(#REF!:#REF!)': f'SUM({q}:{q})',
            'IFERROR(#REF!,#SPILL!)': f'IFERROR({q},#SPILL!)',
            'IFERROR(#REF!,#CALC!)': f'IFERROR({q},#CALC!)',
            'IFERROR(#ref!,#n/a)': f'IFERROR({q},#n/a)',
            'IF(\t#REF!,1,2)': f'IF(\t{q},1,2)',
            'SUM(A1#,#REF!)': f'SUM(A1#,{q})',
        }
        operations = [dict(op='reorder_sheet', sheet=self.sheet, index=1)]
        for formula, expected in cases.items():
            with self.subTest(formula=formula):
                self.assertEqual(r.qualify(formula, 'Test'), expected)
                self.assertFalse(r.surviving_address(formula))
                source = self.source([('Z1', formula, None, 0, {}), ('Z2', '1', None, 1, {})])
                self.roundtrip(source, [])
                self.roundtrip(source, operations)
        source = self.source([('Z1', 'IFERROR(SUM(A1:#REF!),0)', None, 0, {})])
        def wrong(p):
            part = p.sheet(self.sheet)
            p.put(part, p.read(part).replace(b'<v>0</v>', b'<v>5</v>'))
        for ops in ([], operations):
            with self.subTest(structural=bool(ops)), self.assertRaisesRegex(ValueError, 'Z1.*cache'):
                self.roundtrip(source, ops, wrong)
        self.assertEqual(r.qualify('T[\'[#REF!]&"#REF!"&\'#REF!\'!A1', 'Test'),
                         'T[\'[#REF!]&"#REF!"&\'#REF!\'!A1')
        source = self.source([], [({'name': 'Odd'}, 'SUM(A1:#REF!)')])
        self.roundtrip(source, [])
        with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
            with self.assertRaisesRegex(ValueError, 'Không phân tích được tên.*Odd'):
                x.run_uno(source, self.root / 'no.xlsx', operations)

    def test_empty_string_source_cache_counts_as_cached(self):
        source = self.source([('Z1', 'IF(ISNUMBER(#REF!),"yes","")', 'str', '', {})])
        self.roundtrip(source, [])
        self.roundtrip(source, [dict(op='reorder_sheet', sheet=self.sheet, index=1)])

    def test_output_is_validated_once_per_run(self):
        source = self.source([('Z1', 'ERROR.TYPE(#REF!)', None, 4, {})])
        for operations in ([], [dict(op='reorder_sheet', sheet=self.sheet, index=1)]):
            with self.subTest(structural=bool(operations)), \
                 patch.object(r, 'validate', wraps=r.validate) as validate:
                self.roundtrip(source, operations)
                self.assertEqual(validate.call_count, 1)

    def test_temporary_input_shared_array_prefix_and_text(self):
        for prefix in (False, True):
            with self.subTest(prefix=prefix):
                source = self.source([
                    ('Z1', 'IFERROR(SUM(#REF!),7)', None, 7, {'t': 'shared', 'si': '0', 'ref': 'Z1:Z2'}),
                    ('Z2', '', None, 7, {'t': 'shared', 'si': '0'}),
                    ('Z3', 'IFERROR(SUM(#REF!),7)', None, 7, {'t': 'array', 'ref': 'Z3'}),
                    ('Z4', 'COUNTIF(A1:A5,"#REF!")', None, 0, {}),
                ], [({'name': 'Broken', 'localSheetId': '0', 'hidden': '1'}, '#REF!')], prefix)
                p = x.Package(source)
                before = p.read(p.sheet(self.sheet))
                original_xml = x.xml
                def no_dom(raw):
                    self.assertNotIn(b'<worksheet', raw)
                    self.assertNotIn(b'<s:worksheet', raw)
                    return original_xml(raw)
                with patch.object(x, 'xml', side_effect=no_dom):
                    self.assertTrue(r.prepare(p))
                cells = {a: f for a, _, f, _, _ in x.scan_cells(p, p.sheet(self.sheet))}
                qualifier = "'" + self.sheet.replace("'", "''") + "'!#REF!"
                self.assertIn(qualifier, cells['Z1'])
                self.assertIn(qualifier, cells['Z3'])
                self.assertEqual(cells['Z2'], '')
                self.assertEqual(cells['Z4'], 'COUNTIF(A1:A5,"#REF!")')
                self.assertEqual(next(x.xml(p.read('xl/workbook.xml')).iter(x.Q + 'definedName')).text, qualifier)
                p.close()
                # Nhánh ghép cache giữ nguyên text nguồn, kể cả master/array.
                calculated = self.roundtrip(source, [])
                output = self.root / 'cache.xlsx'
                x.transplant_caches(source, calculated, output)
                q = x.Package(output)
                self.assertEqual([f for _, _, f, _, _ in x.scan_cells(q, q.sheet(self.sheet))],
                                 ['IFERROR(SUM(#REF!),7)', '', 'IFERROR(SUM(#REF!),7)', 'COUNTIF(A1:A5,"#REF!")'])
                q.close()
                q = x.Package(source)
                self.assertEqual(q.read(q.sheet(self.sheet)), before)
                q.close()

    def test_quoted_sheet_and_new_user_formula_are_prepared_without_other_normalization(self):
        source = self.source([])
        p = x.Package(source)
        wb = x.xml(p.read('xl/workbook.xml'))
        wb.find(x.Q + 'sheets')[0].set('name', "Test ' sheet")
        p.put('xl/workbook.xml', x.dump(wb))
        x.local_operation(p, dict(op='set_cells', sheet="Test ' sheet",
                                 cells={'Z1': {'formula': 'ERROR.TYPE(#REF!)'}}))
        modified = self.root / 'new-formula.xlsx'
        p.save(modified)
        p.close()
        def engine(p):
            part = p.sheet("Test ' sheet")
            self.assertIn("'Test '' sheet'!#REF!", next(f for _, _, f, _, _ in x.scan_cells(p, part)))
        self.roundtrip(modified, [], engine)
        self.assertEqual(r.qualify('"#REF!"', 'Test'), '"#REF!"')

    def test_names_restore_scope_attributes_rename_and_remove_engine_scopes(self):
        source = self.source([], [({'name': 'Broken', 'hidden': '1', 'comment': 'Giả'}, '#REF!'),
                                 ({'name': 'LocalBroken', 'localSheetId': '0'}, "'" + self.sheet + "'!#REF!")])
        def engine(p):
            wb = x.xml(p.read('xl/workbook.xml'))
            wb.find(x.Q + 'sheets')[0].set('name', 'Renamed')
            parent = wb.find(x.Q + 'definedNames')
            parent[:] = []
            for i in range(2):
                x.E.SubElement(parent, x.Q + 'definedName', name='Broken', localSheetId=str(i)).text = '#REF!'
            p.put('xl/workbook.xml', x.dump(wb))
        output = self.roundtrip(source, [dict(op='rename_sheet', sheet=self.sheet, name='Renamed')], engine)
        p = x.Package(output)
        names = list(x.xml(p.read('xl/workbook.xml')).iter(x.Q + 'definedName'))
        self.assertEqual([(dict(n.attrib), n.text) for n in names], [
            ({'name': 'Broken', 'hidden': '1', 'comment': 'Giả'}, '#REF!'),
            ({'name': 'LocalBroken', 'localSheetId': '0'}, "'Renamed'!#REF!")])
        p.close()

    def test_mixed_name_and_surviving_address_refused_before_engine(self):
        op = [dict(op='insert_rows', sheet=self.sheet, index=1)]
        for formula, names in [('SUM(#REF!A1)', ()), ('SUM(Test!#REF!A1)', ()),
                               ('1', [({'name': 'Mixed'}, 'SUM(A1,#REF!)')]),
                               ('1', [({'name': 'Mixed'}, '#REF!A1')])]:
            source = self.source([('Z1', formula, None, 1, {})], names)
            with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
                with self.assertRaisesRegex(ValueError, '#REF!'):
                    x.run_uno(source, self.root / 'no.xlsx', op)
        self.assertEqual(r.qualify('SUM(#REF!A1)', 'Test'), "SUM('Test'!#REF!)")
        self.assertEqual(r.qualify('SUM(Test!#REF!A1)', 'Test'), 'SUM(Test!#REF!)')
        self.assertFalse(r.surviving_address('SUM(#REF!,A1)'))

    def test_lowercase_output_refused_in_formula_and_name_but_text_allowed(self):
        source = self.source([('Z1', 'IFERROR(SUM(#REF!),7)', None, 7, {})])
        op = [dict(op='reorder_sheet', sheet=self.sheet, index=1)]
        for name in (False, True):
            def engine(p):
                if name:
                    wb = x.xml(p.read('xl/workbook.xml'))
                    parent = x.E.SubElement(wb, x.Q + 'definedNames')
                    x.E.SubElement(parent, x.Q + 'definedName', name='Corrupt').text = '#ref!'
                    p.put('xl/workbook.xml', x.dump(wb))
                else:
                    part = p.sheet(self.sheet)
                    p.put(part, p.read(part).replace(b'#REF!', b'#ref!'))
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, 'Engine.*#ref!'):
                self.roundtrip(source, op, engine)
        source = self.source([('Z1', '"#ref!"', 'str', '#ref!', {})])
        self.roundtrip(source, op)

    def test_risky_functions_compare_value_type_missing_and_mapped_cache(self):
        for fn in sorted(r._RISK):
            for operations in ([], [dict(op='insert_rows', sheet=self.sheet, index=1)]):
                source = self.source([('Z1', fn + '(#REF!)', 'e', '#REF!', {})])
                def engine(p):
                    part = p.sheet(self.sheet)
                    raw = p.read(part)
                    if operations:
                        raw = raw.replace(b'r="Z1"', b'r="Z2"')
                    p.put(part, raw)
                self.roundtrip(source, operations, engine)
                def wrong(p):
                    engine(p)
                    part = p.sheet(self.sheet)
                    p.put(part, p.read(part).replace(b't="e"', b't="str"'))
                with self.subTest(fn=fn, structural=bool(operations)), self.assertRaisesRegex(ValueError, 'Z[12].*cache'):
                    self.roundtrip(source, operations, wrong)
        source = self.source([('Z1', 'ROWS(#REF!)', None, None, {})])
        with self.assertRaisesRegex(ValueError, 'Z1.*cache'):
            self.roundtrip(source, [])
        source = self.source([('Z1', 'COUNTA(#REF!)-COUNTIF(#REF!,"x")', 'e', '#REF!', {})])
        self.roundtrip(source, [dict(op='reorder_sheet', sheet=self.sheet, index=1)])
        self.assertFalse(r.risky('ROWS("#REF!")'))
        self.assertFalse(r.risky('ROWS(SUM(#REF!))'))
        self.assertTrue(r.risky('ROWS((#REF!))'))

    def test_risky_shared_follower_array_and_new_output_refused(self):
        for kind in ('shared', 'array'):
            attrs = {'t': kind, 'ref': 'Z1:Z2'}
            follower = None
            other = {}
            if kind == 'shared':
                attrs['si'] = '0'
                follower, other = '', {'t': 'shared', 'si': '0'}
            source = self.source([('Z1', 'ROWS(#REF!)', None, 2, attrs),
                                  ('Z2', follower, None, 2, other)])
            def engine(p):
                part = p.sheet(self.sheet)
                p.put(part, p.read(part).replace(b'<v>2</v>', b'<v>1</v>'))
            with self.assertRaisesRegex(ValueError, 'Z1.*cache'):
                self.roundtrip(source, [], engine)
        source = self.source([('Z1', '1', None, 1, {})])
        def changed(p):
            part = p.sheet(self.sheet)
            p.put(part, p.read(part).replace(b'<f>1</f>', b'<f>ROWS(#REF!)</f>'))
        with self.assertRaisesRegex(ValueError, 'Z1.*cache nguồn'):
            self.roundtrip(source, [dict(op='reorder_sheet', sheet=self.sheet, index=1)], changed)

    def test_content_pushed_past_edge_refused_before_engine_in_batch(self):
        for address, axis, limit in [('A1048576', 'rows', 1048576), ('XFD1', 'columns', 16384)]:
            for formula in (None, 'IFERROR(SUM(#REF!),7)'):
                source = self.source([(address, formula, None, 7, {})])
                op = dict(op='insert_' + axis, sheet=self.sheet, index=1)
                with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
                    with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
                        x.run_uno(source, self.root / 'no.xlsx', [op])
                p = x.Package(source)
                # Xóa ô cuối trước khi chèn thì không làm mất nội dung.
                r.capture(p, [dict(op='delete_' + axis, sheet=self.sheet, index=limit), op])
                p.close()

    def test_nested_xm_formulas_are_not_prepared_and_survive_engine_paths(self):
        for prefix in (False, True):
            for formula in ('$A$2:$A$4', '#REF!'):
                with self.subTest(prefix=prefix, formula=formula):
                    source = self.source([('Z1', 'ERROR.TYPE(#REF!)', None, 4, {}),
                                          ('Z2', '1', None, 1, {})], prefix=prefix)
                    extension = (f'<extLst xmlns="{x.NS}"><ext uri="{{test}}">'
                        f'<x14:dataValidations xmlns:x14="{ext.X14}" '
                        f'xmlns:xm="{ext.MQ[1:-1]}"><x14:dataValidation type="list">'
                        f'<x14:formula1><xm:f>{formula}</xm:f></x14:formula1>'
                        '<xm:sqref>B2:B4</xm:sqref></x14:dataValidation>'
                        '</x14:dataValidations></ext></extLst>').encode()
                    p = x.Package(source)
                    part = p.sheet(self.sheet)
                    raw = p.read(part)
                    end = raw.rfind(b'</')
                    p.put(part, raw[:end] + extension + raw[end:])
                    p.save(self.root / 'nested.xlsx')
                    p.close()
                    p = x.Package(self.root / 'nested.xlsx')
                    fragment = x.fragment
                    def only_ref_fragment(raw, ns):
                        self.assertIn(b'#REF!', raw)
                        self.assertNotIn(b'xm:f', raw)
                        return fragment(raw, ns)
                    with patch.object(x, 'fragment', side_effect=only_ref_fragment):
                        self.assertTrue(r.prepare(p))
                    self.assertIn(extension, p.read(part))
                    p.close()
                    for operations in ([], [dict(op='insert_rows', sheet=self.sheet, index=100)]):
                        output = self.roundtrip(self.root / 'nested.xlsx', operations)
                        q = x.Package(output)
                        try:
                            payload = ext.capture(q, q.sheet(self.sheet))
                            self.assertEqual(next(payload['ext'].iter(ext.MQ + 'f')).text, formula)
                            self.assertEqual(next(payload['ext'].iter(ext.MQ + 'sqref')).text, 'B2:B4')
                        finally:
                            q.close()
                    def engine(command, **kwargs):
                        req = json.loads(Path(command[-1]).read_text())
                        q = x.Package(req['source'])
                        try:
                            self.assertEqual(next(ext.capture(q, q.sheet(self.sheet))['ext'].iter(ext.MQ + 'f')).text,
                                             formula)
                            q.save(req['output'])
                        finally:
                            q.close()
                        return subprocess.CompletedProcess(command, 0, '{"calculate_all":true}', '')
                    output = self.root / 'nested-local.xlsx'
                    with patch.object(x, '_runtime', return_value=('unused', 'unused')), \
                         patch.object(x.subprocess, 'run', side_effect=engine):
                        x.edit(self.root / 'nested.xlsx', output, {'operations': [
                            dict(op='set_cells', sheet=self.sheet, cells={'Z3': 5})]})
                    q = x.Package(output)
                    try:
                        self.assertEqual(next(ext.capture(q, q.sheet(self.sheet))['ext'].iter(ext.MQ + 'f')).text,
                                         formula)
                        self.assertEqual(dict((a, v) for a, v, _, _, _ in x.scan_cells(q, q.sheet(self.sheet)))['Z3'], 5)
                    finally:
                        q.close()

    def test_ref_free_sheets_skip_cell_walk_and_validation(self):
        source = self.source([('Z1', 'SUM(A1:A5)', None, 0, {})])
        p = x.Package(source)
        try:
            with patch.object(x.E, 'iterparse', side_effect=AssertionError('Không duyệt ô')), \
                 patch.object(x, 'shared_strings', side_effect=AssertionError('Không đọc strings')), \
                 patch.object(r, 'locations', side_effect=AssertionError('Không ánh xạ ô')):
                state = r.capture(p, [])
            with patch.object(x, 'scan_cells', side_effect=AssertionError('Không quét lại ô')), \
                 patch.object(x, 'iter_elements', side_effect=AssertionError('Không quét lại XML')):
                r.validate(p, state, structural=True)
            self.assertEqual(state['caches'], {})
            iterparse = x.E.iterparse
            def no_cell_walk(*args, **kwargs):
                self.assertNotEqual(kwargs.get('tag'), x.Q + 'c')
                return iterparse(*args, **kwargs)
            with patch.object(x.E, 'iterparse', side_effect=no_cell_walk), \
                 patch.object(x, 'fragment', side_effect=AssertionError('Không phân tích ô an toàn')), \
                 patch.object(r, 'locations', side_effect=AssertionError('Không ánh xạ ô')):
                r.capture(p, [dict(op='insert_rows', sheet=self.sheet, index=1)])
        finally:
            p.close()

    def test_validation_detects_new_ref_and_checks_shared_array_followers(self):
        source = self.source([('Z1', '1', None, 1, {})])
        def engine(p):
            part = p.sheet(self.sheet)
            p.put(part, p.read(part).replace(b'<f>1</f>', b'<f>SUM(#ref!)</f>'))
        with self.assertRaisesRegex(ValueError, '#ref!'):
            self.roundtrip(source, [dict(op='reorder_sheet', sheet=self.sheet, index=1)], engine)
        for kind in ('shared', 'array'):
            attrs = {'t': kind, 'ref': 'Z1:Z2'}
            if kind == 'shared':
                attrs['si'] = '0'
            source = self.source([('Z1', 'ROWS(#REF!)', None, 2, attrs),
                                  ('Z2', '' if kind == 'shared' else None, None, 2,
                                   {'t': 'shared', 'si': '0'} if kind == 'shared' else {})])
            def follower(p):
                part = p.sheet(self.sheet)
                root = x.xml(p.read(part))
                root.find(f'.//{x.Q}c[@r="Z2"]/{x.Q}v').text = '1'
                p.put(part, x.dump(root))
            with self.subTest(kind=kind), self.assertRaisesRegex(ValueError, 'Z2.*cache'):
                self.roundtrip(source, [], follower)

    def test_edge_positions_follow_rename_copy_and_cross_axis_deletion(self):
        for address, axis, other_axis in [('A1048576', 'rows', 'columns'),
                                          ('XFD1', 'columns', 'rows')]:
            source = self.source([(address, None, None, 7, {})])
            rename_copy = [dict(op='rename_sheet', sheet=self.sheet, name='Renamed'),
                           dict(op='copy_sheet', sheet='Renamed', name='Copy')]
            insert = dict(op='insert_' + axis, sheet='Copy', index=1)
            with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
                with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
                    x.run_uno(source, self.root / 'no.xlsx', rename_copy + [insert])
            p = x.Package(source)
            try:
                # Xóa theo trục kia cũng có thể loại hết nội dung ở biên.
                r.capture(p, rename_copy + [dict(op='delete_' + other_axis, sheet='Copy', index=1), insert])
                r.capture(p, rename_copy + [dict(op='delete_sheet', sheet='Copy'),
                                          dict(op='insert_' + axis, sheet=self.other, index=1)])
            finally:
                p.close()

    def test_edge_positions_respect_moves_overwrites_and_repeated_inserts(self):
        for axis, address in [('rows', 'A1048576'), ('columns', 'XFD1')]:
            limit = 1048576 if axis == 'rows' else 16384
            insert = dict(op='insert_' + axis, sheet=self.sheet, index=1, count=2)
            move_away = dict(op='move_' + axis, sheet=self.sheet, start=limit, count=1, destination=8)
            overwrite = dict(op='move_' + axis, sheet=self.sheet, start=8, count=1, destination=limit)
            for prefix in (False, True):
                source = self.source([(address, None, None, 7, {})], prefix=prefix)
                p = x.Package(source)
                try:
                    r.capture(p, [move_away, insert])
                    r.capture(p, [overwrite, insert])  # Ô nguồn trống ghi đè ô cuối.
                    with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
                        r.capture(p, [move_away, overwrite, insert])
                finally:
                    p.close()
            near = 'A1048574' if axis == 'rows' else 'XFB1'
            source = self.source([(near, None, None, 7, {})])
            p = x.Package(source)
            try:
                r.capture(p, [insert])
                with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
                    r.capture(p, [insert, insert])
            finally:
                p.close()

    def test_styled_empty_edge_is_allowed_but_empty_string_is_content(self):
        for typ, value, refused in [(None, None, False), ('str', '', True), ('inlineStr', None, True)]:
            source = self.source([('XFD1048576', None, typ, value, {})])
            p = x.Package(source)
            try:
                op = [dict(op='insert_rows', sheet=self.sheet, index=1)]
                if refused:
                    with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
                        r.capture(p, op)
                else:
                    r.capture(p, op)
            finally:
                p.close()

    def test_axis_edges_full_spans_and_refusals(self):
        for axis, limit in [('rows', 1048576), ('columns', 16384)]:
            insert = dict(op='insert_' + axis, index=1, count=2)
            self.assertEqual(x.map_axis(10, limit, insert), [(12, limit)])
            for op in (insert, dict(op='delete_' + axis, index=5)):
                self.assertEqual(x.map_axis(1, limit, op), [(1, limit)])
            for a, b in [(limit, limit), (limit-1, limit), (10, limit-1)]:
                with self.assertRaisesRegex(ValueError, 'vượt giới hạn'):
                    x.map_axis(a, b, insert)
        self.assertEqual(x.map_reference('D105:E1048576', dict(op='insert_rows', index=1)), ['D106:E1048576'])
        self.assertEqual(x.map_reference('D105:XFD106', dict(op='insert_columns', index=1)), ['E105:XFD106'])
        self.assertEqual(x.map_reference('D1:E1048576', dict(op='delete_rows', index=1)), ['D1:E1048576'])


if __name__ == '__main__':
    unittest.main()
