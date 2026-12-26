"""Kiểm tra biên XML, UNO, cached values và roundtrip bằng reader độc lập."""

import os
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
try:
    from editing import excel
    from lxml import etree as E
except ImportError as e:
    raise unittest.SkipTest("Dùng .venv/bin/python -P để có editing dependencies: " + str(e))


class ExcelEditTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory(prefix="office-excel-tests-")
        cls.root = Path(cls.tmp.name)
        cls.source = cls.root / "source.xlsx"
        subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "create",
                "--format",
                "xlsx",
                "--input",
                str(ROOT / "native/examples/budget.xlsx.json"),
                "--output",
                str(cls.source),
            ],
            check=True,
            capture_output=True,
        )

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def edit(self, ops, checks=None):
        output = self.root / ("output-" + str(len(list(self.root.iterdir()))) + ".xlsx")
        spec = {"schema_version": 1, "operations": ops, "checks": checks or []}
        receipt = excel.edit(self.source, output, spec)
        excel.verify(self.source, output, spec)
        return output, receipt

    def test_sheet_properties_preserves_freeze_and_sheet_pr(self):
        p = excel.Package(self.source)
        self.addCleanup(p.close)
        part = p.sheet('Ngân sách')
        raw = p.read(part)
        pr = excel.get_element(raw, 'sheetPr')
        if pr is None:
            pr = excel.node('sheetPr')
        pr.set('codeName', 'Budget')
        pr.append(excel.node('outlinePr', {'summaryBelow': '0'}))
        p.put(part, excel.set_element(raw, 'sheetPr', pr))
        excel.local_operation(p, {'op': 'freeze_panes', 'sheet': 'Ngân sách', 'cell': 'B3'})
        before = excel.get_element(p.read(part), 'sheetViews').find('.//' + excel.Q + 'pane')
        excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ngân sách', 'tab_color': 'FF0000', 'gridlines': False, 'zoom': 125})
        raw = p.read(part)
        pr = excel.get_element(raw, 'sheetPr')
        self.assertEqual(pr.get('codeName'), 'Budget')
        self.assertEqual(pr.find(excel.Q + 'outlinePr').get('summaryBelow'), '0')
        self.assertEqual(pr.find(excel.Q + 'tabColor').get('rgb'), 'FFFF0000')
        view = excel.get_element(raw, 'sheetViews')[0]
        self.assertEqual((view.get('zoomScale'), view.get('showGridLines')), ('125', '0'))
        self.assertEqual(dict(view.find(excel.Q + 'pane').attrib), dict(before.attrib))
        excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ngân sách', 'tab_color': None})
        self.assertIsNone(excel.get_element(p.read(part), 'sheetPr').find(excel.Q + 'tabColor'))

    def test_sheet_properties_hidden_active_tab_and_last_visible(self):
        p = excel.Package(self.source)
        self.addCleanup(p.close)
        excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ngân sách', 'state': 'veryHidden'})
        root = excel.xml(p.read('xl/workbook.xml'))
        self.assertEqual(root.find(excel.Q + 'sheets')[0].get('state'), 'veryHidden')
        for view in root.iter(excel.Q + 'workbookView'):
            self.assertEqual(view.get('activeTab'), '1')
        with self.assertRaises(ValueError):
            excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ghi chú', 'state': 'hidden'})
        excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ngân sách', 'state': 'visible'})

    def test_sheet_properties_empty_sheet_views_tab_selected_and_missing_book_views(self):
        p = excel.Package(self.source)
        self.addCleanup(p.close)
        part = p.sheet('Ngân sách')
        # <sheetViews/> rỗng không gây IndexError.
        p.put(part, excel.set_element(p.read(part), 'sheetViews', excel.node('sheetViews')))
        excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ngân sách', 'gridlines': False, 'zoom': 110})
        sv = excel.get_element(p.read(part), 'sheetViews').find(excel.Q + 'sheetView')
        self.assertEqual((sv.get('showGridLines'), sv.get('zoomScale')), ('0', '110'))

        # Ẩn sheet đang có tabSelected="1" và workbook thiếu <bookViews>.
        views = excel.get_element(p.read(part), 'sheetViews')
        views.find(excel.Q + 'sheetView').set('tabSelected', '1')
        p.put(part, excel.set_element(p.read(part), 'sheetViews', views))
        wb = excel.xml(p.read('xl/workbook.xml'))
        for bv in wb.findall(excel.Q + 'bookViews'):
            wb.remove(bv)
        p.put('xl/workbook.xml', excel.dump(wb))
        excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ngân sách', 'state': 'hidden'})
        sv_after = excel.get_element(p.read(part), 'sheetViews').find(excel.Q + 'sheetView')
        self.assertNotIn('tabSelected', sv_after.attrib)
        wb_after = excel.xml(p.read('xl/workbook.xml'))
        tags = [E.QName(x).localname for x in wb_after]
        self.assertLess(tags.index('bookViews'), tags.index('sheets'))
        self.assertEqual(wb_after.find(f'.//{excel.Q}workbookView').get('activeTab'), '1')

    def test_sheet_properties_invalid_values(self):
        for fields in ({}, {'zoom': 9}, {'zoom': 401}, {'zoom': True}, {'state': 'invalid'}, {'tab_color': 'oops'}, {'gridlines': 'false'}):
            with self.subTest(fields=fields):
                p = excel.Package(self.source)
                try:
                    with self.assertRaises(ValueError):
                        excel.local_operation(p, {'op': 'sheet_properties', 'sheet': 'Ngân sách', **fields})
                finally:
                    p.close()

    def reader(self, path):
        import openpyxl

        return openpyxl.load_workbook(path)

    def test_01_data_recalc_cache_fidelity_literals(self):
        out, receipt = self.edit(
            [
                {
                    "op": "set_cells",
                    "sheet": "Ngân sách",
                    "cells": {"B4": 2000, "D2": "=SUM(1,2)", "E2": "Đối soát <&>\nDòng 2"},
                },
                {
                    "op": "import_data",
                    "sheet": "Ghi chú",
                    "start": "A3",
                    "values": [["=1+1", True, None, 42]],
                },
            ],
            [{"sheet": "Ngân sách", "cell": "B7", "value": 2750}],
        )
        self.assertTrue(receipt["recalculated"])
        w = self.reader(out)
        self.assertEqual(w["Ngân sách"]["D2"].data_type, "s")
        self.assertEqual(w["Ghi chú"]["A3"].data_type, "s")
        w.close()
        with zipfile.ZipFile(self.source) as a, zipfile.ZipFile(out) as b:
            for name in a.namelist():
                if name not in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"):
                    self.assertEqual(a.read(name), b.read(name), name)

    def test_02_bulk_clear_formula_fill_find_replace(self):
        out, _ = self.edit(
            [
                {"op": "set_range", "sheet": "Ghi chú", "start": "A3", "values": [[1, 2], [3, 4]]},
                {"op": "fill_formula", "sheet": "Ghi chú", "range": "C3:C4", "formula": "=SUM(A3:B3)"},
                {"op": "clear_range", "sheet": "Ghi chú", "range": "A4:A4"},
                {"op": "find_replace", "sheet": "Ghi chú", "find": "Dữ liệu", "replace": "Ghi nhận"},
            ],
            [
                {"sheet": "Ghi chú", "cell": "C3", "value": 3},
                {"sheet": "Ghi chú", "cell": "C4", "value": 4},
                {"sheet": "Ghi chú", "cell": "C4", "formula": "SUM(A4:B4)"},
                {"sheet": "Ghi chú", "cell": "A4", "value": None},
                {"sheet": "Ghi chú", "cell": "D6", "value": "Ghi nhận mẫu"},
            ],
        )

    def test_03_styles_layout_objects(self):
        png = self.root / "tiny.png"
        from PIL import Image

        Image.new("RGB", (4, 4), "red").save(png)
        out, receipt = self.edit(
            [
                {
                    "op": "style",
                    "sheet": "Ngân sách",
                    "range": "B4:B5",
                    "style": {
                        "fill": "CEF1FF",
                        "font": {"bold": True, "color": "123456"},
                        "number_format": "0.000",
                        "alignment": {"wrapText": True},
                        "border": {"bottom": {"style": "thin", "color": "FF0000"}},
                    },
                },
                {"op": "style", "sheet": "Ghi chú", "range": "J10:J10", "style": {"fill": "FFFF00"}},
                {"op": "column_width", "sheet": "Ghi chú", "columns": "B:D", "width": 32},
                {"op": "row_height", "sheet": "Ghi chú", "start": 9, "end": 10, "height": 24},
                {"op": "merge", "sheet": "Ghi chú", "range": "E2:F2"},
                {"op": "auto_filter", "sheet": "Ghi chú", "range": "A2:D9"},
                {"op": "freeze_panes", "sheet": "Ghi chú", "cell": "D6"},
                {"op": "validation", "sheet": "Ghi chú", "range": "B3:B10", "formula1": '"X,Y"'},
                {
                    "op": "conditional_format",
                    "sheet": "Ghi chú",
                    "range": "D3:D9",
                    "formula": "D3>1",
                    "style": {"fill": "FF0000"},
                },
                {
                    "op": "print_settings",
                    "sheet": "Ghi chú",
                    "area": "A1:F11",
                    "orientation": "landscape",
                    "fit_width": 1,
                    "fit_height": 0,
                    "repeat_rows": "1:2",
                    "margins": {
                        "left": 0.3,
                        "right": 0.3,
                        "top": 0.5,
                        "bottom": 0.5,
                        "header": 0.2,
                        "footer": 0.2,
                    },
                },
                {"op": "defined_name", "name": "MyArea", "formula": "'Ghi chú'!$A$1:$F$11"},
                {
                    "op": "hyperlink",
                    "sheet": "Ghi chú",
                    "cell": "D6",
                    "target": "https://example.com",
                    "tooltip": "Nguồn",
                },
                {
                    "op": "comment",
                    "sheet": "Ghi chú",
                    "cell": "D6",
                    "text": "Kiểm tra <&>",
                    "author": "Toolkit",
                },
                {
                    "op": "table",
                    "sheet": "Ghi chú",
                    "range": "A15:B17",
                    "name": "Audit",
                    "headers": ["Tên", "Giá trị"],
                },
                {
                    "op": "chart",
                    "sheet": "Ghi chú",
                    "cell": "L2",
                    "type": "column",
                    "title": "Kiểm tra",
                    "series": [
                        {
                            "name": "Chi phí",
                            "values": "'Ngân sách'!$B$4:$B$5",
                            "categories": "'Ngân sách'!$A$4:$A$5",
                        }
                    ],
                },
                {
                    "op": "image",
                    "sheet": "Ghi chú",
                    "cell": "L20",
                    "path": str(png),
                    "width": 30,
                    "height": 30,
                },
            ]
        )
        self.assertTrue(receipt["recalculated"])
        w = self.reader(out)
        s = w["Ghi chú"]
        self.assertEqual(w["Ngân sách"]["B4"].value, 1200.5)
        self.assertEqual(w["Ngân sách"]["B4"].fill.fgColor.rgb, "FFCEF1FF")
        self.assertEqual(s.freeze_panes, "D6")
        self.assertEqual(s.column_dimensions["B"].width, 32)
        self.assertEqual(s.row_dimensions[9].height, 24)
        self.assertIn("E2:F2", s.merged_cells)
        self.assertEqual(s["D6"].comment.text, "Kiểm tra <&>")
        self.assertEqual(s["D6"].hyperlink.target, "https://example.com")
        self.assertEqual(len(s._charts), 1)
        self.assertEqual(len(s._images), 1)
        self.assertIn("Audit", s.tables)
        self.assertIn("MyArea", w.defined_names)
        w.close()

    def test_04_structural_dependent_references_and_group(self):
        out, receipt = self.edit(
            [
                {"op": "insert_rows", "sheet": "Ngân sách", "index": 4, "count": 1},
                {"op": "rename_sheet", "sheet": "Ngân sách", "name": "Q1 mới"},
                {"op": "copy_sheet", "sheet": "Ghi chú", "name": "Bản sao", "index": 1},
                {"op": "add_sheet", "name": "Mới"},
                {"op": "reorder_sheet", "sheet": "Mới", "index": 2},
            ],
            [{"sheet": "Q1 mới", "cell": "B8", "value": 1950.5}],
        )
        self.assertEqual(len(receipt["phases"]), 1)
        self.assertEqual(receipt["phases"][0]["operations"], 5)
        w = self.reader(out)
        self.assertEqual(w.sheetnames[:2], ["Bản sao", "Mới"])
        self.assertIn("B5:B6", w["Q1 mới"]["B8"].value)
        w.close()

    def test_05_delete_columns_rows_move(self):
        out, _ = self.edit(
            [
                {"op": "delete_rows", "sheet": "Ghi chú", "index": 2},
                {"op": "insert_columns", "sheet": "Ghi chú", "index": 2},
                {"op": "delete_columns", "sheet": "Ghi chú", "index": 2},
                {"op": "move_rows", "sheet": "Ghi chú", "start": 5, "count": 1, "destination": 10},
            ],
            [
                {"sheet": "Ghi chú", "cell": "D10", "value": "Dữ liệu mẫu"},
                {"sheet": "Ghi chú", "cell": "D5", "value": None},
            ],
        )

    def test_06_negative_inputs(self):
        bad = [
            {"op": "wat", "sheet": "Ghi chú"},
            {"op": "set_cells", "sheet": "Ghi chú", "cells": {"A0": 1}},
            {"op": "set_cells", "sheet": "Ghi chú", "cells": {"A1": {}}},
            {"op": "set_cells", "sheet": "Ghi chú", "cells": {"A1": {"style": 1}}},
            {"op": "set_cells", "sheet": "Ghi chú", "cells": {"A1": {"value": 1, "style": 99999}}},
            {"op": "column_width", "sheet": "Ghi chú", "columns": "XFE", "width": 1},
            {"op": "fill_formula", "sheet": "Ghi chú", "range": "A1:A1", "formula": "=B2", "origin": "C3"},
            {"op": "rename_sheet", "sheet": "Ghi chú", "name": "Bad/name"},
            {"op": "set_cells", "sheet": "Không có", "cells": {"A1": 1}},
            {"op": "hyperlink", "sheet": "Ghi chú", "cell": "A1", "target": "file:///etc/passwd"},
        ]
        for op in bad:
            with self.subTest(op=op), self.assertRaises(ValueError):
                self.edit([op])
        with self.assertRaises(ValueError):
            self.edit([{"op": "move_rows", "sheet": "Ghi chú", "start": 1, "count": 1, "destination": 6}])

    def test_structural_move_rejects_overlap_in_both_directions(self):
        for axis in ('rows', 'columns'):
            for destination in (6, 9, 10, 11, 14):
                with self.subTest(axis=axis, destination=destination):
                    with self.assertRaisesRegex(ValueError, 'chồng lấn'):
                        excel.validate_structural(dict(op='move_' + axis, sheet='Ghi chú',
                                                       start=10, count=5, destination=destination))
            for destination in (1, 5, 15, 20):
                excel.validate_structural(dict(op='move_' + axis, sheet='Ghi chú',
                                               start=10, count=5, destination=destination))

    def test_conditional_format_keeps_custom_and_builtin_number_formats(self):
        for style, code in (({'number_format': '0.0000" kg"'}, '0.0000" kg"'),
                            (0, None)):
            with self.subTest(style=style):
                p = excel.Package(self.source)
                self.addCleanup(p.close)
                # Style index cũng có thể trỏ tới builtin numFmtId.
                if isinstance(style, int):
                    styles = excel.xml(p.read('xl/styles.xml'))
                    styles.find(excel.Q + 'cellXfs')[0].set('numFmtId', '14')
                    p.put('xl/styles.xml', excel.dump(styles))
                    code = 'mm-dd-yy'
                excel.local_operation(p, dict(op='conditional_format', sheet='Ghi chú',
                                             range='A1:A3', formula='A1>0', style=style))
                styles = excel.xml(p.read('xl/styles.xml'))
                fmt = styles.find(excel.Q + 'dxfs')[-1].find(excel.Q + 'numFmt')
                self.assertIsNotNone(fmt)
                self.assertEqual(fmt.get('formatCode'), code)

    def test_cache_transplant_rejects_changed_date_system(self):
        for source_flag, calculated_flag in (('0', '1'), ('1', '0')):
            paths = []
            for label, flag in (('original', source_flag), ('calculated', calculated_flag)):
                p = excel.Package(self.source)
                try:
                    root = excel.xml(p.read('xl/workbook.xml'))
                    root.find(excel.Q + 'workbookPr').set('date1904', flag)
                    p.put('xl/workbook.xml', excel.dump(root))
                    # Cùng ngày 1904-02-01: serial lệch 1.462 giữa hai hệ.
                    serial = 31 if flag == '1' else 1493
                    part = p.sheet('Ghi chú')
                    raw = excel.patch_cells(p.read(part), {'A2': serial, 'B2': {'formula': 'A2'}})
                    tree = excel.xml(raw)
                    cell = tree.find(f'.//{excel.Q}c[@r="B2"]')
                    cell.append(excel.node('v', text=serial))
                    p.put(part, excel.dump(tree))
                    excel.local_operation(p, dict(op='style', sheet='Ghi chú', range='A2:B2',
                                                 style={'number_format': 'yyyy-mm-dd'}))
                    path = self.root / f'epoch-{label}-{source_flag}.xlsx'
                    p.save(path)
                    paths.append(path)
                finally:
                    p.close()
            output = self.root / f'epoch-rejected-{source_flag}.xlsx'
            with self.subTest(source_flag=source_flag), self.assertRaisesRegex(ValueError, '1904'):
                excel.transplant_caches(*paths, output)
            self.assertFalse(output.exists())

    def test_uno_receipt_rejects_changed_date_system_without_engine(self):
        def engine(command, **kwargs):
            req = json.loads(Path(command[-1]).read_text())
            p = excel.Package(req['source'])
            try:
                root = excel.xml(p.read('xl/workbook.xml'))
                root.find(excel.Q + 'workbookPr').set('date1904', '1')
                p.put('xl/workbook.xml', excel.dump(root))
                p.save(req['output'])
            finally:
                p.close()
            return subprocess.CompletedProcess(command, 0, '{"calculate_all": true}', '')

        with patch.object(excel, '_runtime', return_value=('unused', 'unused')):
            with patch.object(excel.subprocess, 'run', side_effect=engine):
                with self.assertRaisesRegex(ValueError, '1904'):
                    excel.run_uno(self.source, self.root / 'epoch-engine.xlsx',
                                  [dict(op='insert_rows', sheet='Ghi chú', index=2)])

    def test_structural_uno_roundtrip_preserves_metadata(self):
        """Coordinator chạy ngoài sandbox: không bỏ qua nếu UNO bị chặn."""
        source = self.root / 'structure-metadata.xlsx'
        p = excel.Package(self.source)
        try:
            ops = [
                dict(op='set_cells', cells={'H7': 'Nhãn', 'I7': 'Số', 'H8': 'A', 'I8': 2,
                                           'H9': 'B', 'I9': 3}),
                dict(op='defined_name', name='LocalArea', formula="'Ghi chú'!$H$8:$I$9"),
                dict(op='merge', range='E2:F2'),
                dict(op='validation', range='H2:H4', type='whole', operator='between',
                     formula1='1', formula2='10'),
                dict(op='conditional_format', range='H2:H4', formula='H2>0', style={'fill': 'FF0000'}),
                dict(op='hyperlink', cell='D6', target="#'Ngân sách'!B4"),
                dict(op='comment', cell='D6', text='Giữ ghi chú', author='QA'),
                dict(op='table', range='H7:I9', name='MetadataTable'),
                dict(op='row_height', start=6, end=6, height=27, hidden=True),
                dict(op='column_width', columns='D', width=22, hidden=True),
                dict(op='freeze_panes', cell='B3'),
                dict(op='print_settings', area='A1:K10', repeat_rows='1:1'),
            ]
            for op in ops:
                excel.local_operation(p, dict(sheet='Ghi chú', **op))
            excel.local_operation(p, dict(op='defined_name', sheet='Ngân sách', name='LocalArea',
                                         formula="'Ngân sách'!$B$4"))
            p.save(source)
        finally:
            p.close()
        output = self.root / 'structure-metadata-roundtrip.xlsx'
        spec = {'operations': [dict(op=kind + axis, sheet='Ghi chú', index=2)
                               for axis in ('rows', 'columns') for kind in ('insert_', 'delete_')]}
        excel.edit(source, output, spec)
        excel.verify(source, output, spec)
        before, after = self.reader(source), self.reader(output)
        try:
            for name in before.sheetnames:
                a, b = before[name], after[name]
                self.assertEqual({str(r) for r in a.merged_cells.ranges}, {str(r) for r in b.merged_cells.ranges})
                self.assertEqual({n: v.attr_text for n, v in a.defined_names.items()},
                                 {n: v.attr_text for n, v in b.defined_names.items()})
                self.assertEqual({n: a.tables[n].ref for n in a.tables}, {n: b.tables[n].ref for n in b.tables})
                chart_refs = lambda s: [[e.text for e in c._write().iter() if e.tag.endswith('}f')]
                                        for c in s._charts]
                self.assertEqual(chart_refs(a), chart_refs(b))
            a, b = before['Ghi chú'], after['Ghi chú']
            self.assertEqual(a['D6'].comment.text, b['D6'].comment.text)
            self.assertEqual(a['D6'].hyperlink.location, b['D6'].hyperlink.location)
            self.assertEqual(a.freeze_panes, b.freeze_panes)
            self.assertEqual(str(a.print_area), str(b.print_area))
            self.assertEqual(a.row_dimensions[6].height, b.row_dimensions[6].height)
            self.assertEqual(a.row_dimensions[6].hidden, b.row_dimensions[6].hidden)
            self.assertAlmostEqual(a.column_dimensions['D'].width, b.column_dimensions['D'].width, places=2)
            self.assertEqual(a.column_dimensions['D'].hidden, b.column_dimensions['D'].hidden)
            vals = lambda s: [(str(v.sqref), v.type, v.operator, v.formula1, v.formula2)
                              for v in s.data_validations.dataValidation]
            self.assertEqual(vals(a), vals(b))
            rules = lambda s: [(str(k.sqref), r.type, r.formula) for k, rs in s.conditional_formatting._cf_rules.items() for r in rs]
            self.assertEqual(rules(a), rules(b))
        finally:
            before.close()
            after.close()

    def test_structural_uno_inserted_rows_columns_are_visible(self):
        source, output = self.root / 'hidden.xlsx', self.root / 'hidden-out.xlsx'
        p = excel.Package(self.source)
        try:
            excel.local_operation(p, dict(op='row_height', sheet='Ghi chú', start=5, end=5, height=27, hidden=True))
            excel.local_operation(p, dict(op='column_width', sheet='Ghi chú', columns='E', width=22, hidden=True))
            p.save(source)
        finally:
            p.close()
        excel.edit(source, output, {'operations': [dict(op='insert_rows', sheet='Ghi chú', index=5),
                                                   dict(op='insert_columns', sheet='Ghi chú', index=5)]})
        w = self.reader(output)
        try:
            s = w['Ghi chú']
            self.assertEqual([s.row_dimensions[5].hidden, s.row_dimensions[6].hidden], [False, True])
            hidden = {n for d in s.column_dimensions.values() if d.hidden for n in range(d.min, d.max + 1)}
            self.assertEqual(hidden, {6})
        finally:
            w.close()

    def test_structural_uno_1904_text_and_modern_formula(self):
        """Coordinator chạy ngoài sandbox; lỗi hàm phải từ chối, không publish."""
        import datetime as dt

        source, output = self.root / 'modern-1904.xlsx', self.root / 'modern-1904-out.xlsx'
        p = excel.Package(self.source)
        try:
            wb = excel.xml(p.read('xl/workbook.xml'))
            wb.find(excel.Q + 'workbookPr').set('date1904', '1')
            p.put('xl/workbook.xml', excel.dump(wb))
            excel.local_operation(p, dict(op='set_cells', sheet='Ghi chú', cells={
                'A2': '00123', 'A3': '1E10', 'A4': '2026-12-24', 'A5': {'date': '1904-01-02'},
                'C2': {'formula': '_xlfn.XLOOKUP(1,{1,2},{10,20})'},
                'D2': {'formula': 'A5+1'},
            }))
            excel.local_operation(p, dict(op='style', sheet='Ghi chú', range='D2',
                                         style={'number_format': 'yyyy-mm-dd'}))
            p.save(source)
        finally:
            p.close()
        spec = {'schema_version': 1, 'operations': [dict(op='insert_rows', sheet='Ghi chú', index=2)],
                'checks': [dict(sheet='Ghi chú', cell='C3', value=10),
                           dict(sheet='Ghi chú', cell='D3', value=2)]}
        spec_path = self.root / 'modern-1904.json'
        spec_path.write_text(json.dumps(spec), encoding='utf-8')
        result = subprocess.run([sys.executable, '-P', str(ROOT / 'office.py'), 'edit',
                                 '--input', str(source), '--output', str(output),
                                 '--spec', str(spec_path), '--timeout', '40'],
                                capture_output=True, text=True,
                                env={**os.environ, 'OFFICE_MEMORY_MAX': '768M'}, timeout=45)
        if result.returncode:
            # Chỉ chấp nhận từ chối tính năng/hàm, không che lỗi môi trường UNO.
            self.assertRegex(json.loads(result.stderr)['error'], 'Workbook có lỗi|Tính lại có lỗi|từ chối')
            self.assertFalse(output.exists())
            return
        w = self.reader(output)
        import openpyxl

        cached = openpyxl.load_workbook(output, data_only=True)
        try:
            self.assertEqual(w.epoch, dt.datetime(1904, 1, 1))
            for address, value in (('A3', '00123'), ('A4', '1E10'), ('A5', '2026-12-24')):
                self.assertEqual(w['Ghi chú'][address].value, value)
                self.assertEqual(w['Ghi chú'][address].data_type, 's')
            self.assertIn('XLOOKUP(', w['Ghi chú']['C3'].value)
            self.assertEqual(cached['Ghi chú']['D3'].value, dt.datetime(1904, 1, 3))
        finally:
            w.close()
            cached.close()

    def test_structural_uno_local_name_scope_after_sheet_changes(self):
        """Coordinator chạy ngoài sandbox: scope theo sheet, không theo index cũ."""
        source = self.root / 'local-name-source.xlsx'
        p = excel.Package(self.source)
        try:
            for sheet, ref in (('Ngân sách', '$B$4'), ('Ghi chú', '$D$6')):
                excel.local_operation(p, dict(op='defined_name', sheet=sheet, name='LocalArea',
                                             formula=f"'{sheet}'!{ref}"))
            excel.local_operation(p, dict(op='defined_name', name='GlobalArea', formula="'Ghi chú'!$D$6"))
            p.save(source)
        finally:
            p.close()
        output = self.root / 'local-name-out.xlsx'
        spec = {'operations': [dict(op='add_sheet', name='Đầu', index=1),
                               dict(op='copy_sheet', sheet='Ghi chú', name='Bản sao', index=2),
                               dict(op='reorder_sheet', sheet='Ngân sách', index=4),
                               dict(op='rename_sheet', sheet='Ghi chú', name='Ghi chú mới')]}
        excel.edit(source, output, spec)
        excel.verify(source, output, spec)
        w = self.reader(output)
        try:
            for sheet, ref in (('Ngân sách', '$B$4'), ('Bản sao', '$D$6'), ('Ghi chú mới', '$D$6')):
                self.assertEqual(list(w[sheet].defined_names['LocalArea'].destinations), [(sheet, ref)])
            self.assertEqual(list(w.defined_names['GlobalArea'].destinations), [('Ghi chú mới', '$D$6')])
        finally:
            w.close()

    def test_07_cache_error_and_engine_unavailable_fail_closed(self):
        with self.assertRaises(ValueError):
            self.edit([{"op": "set_formula", "sheet": "Ghi chú", "range": "B2", "formula": "=1/0"}])
        with patch.dict(os.environ, {"OFFICE_UNO_PYTHON": "/missing/python"}):
            with self.assertRaises(ValueError):
                self.edit([{"op": "set_cells", "sheet": "Ghi chú", "cells": {"B2": 2}}])
        with self.assertRaises(ValueError):
            excel.verify(None, self.source, {"checks": [{"sheet": "Ngân sách", "cell": "B7", "value": 1}]})

    def ref_source(self, formula, value, typ=None, name=False, cdata=False):
        p = excel.Package(self.source)
        try:
            part = p.sheet('Ghi chú')
            raw = excel.patch_cells(p.read(part), {'Z1': {'formula': formula}})
            def cache(c):
                if c.get('r') == 'Z1':
                    if typ:
                        c.set('t', typ)
                    excel.E.SubElement(c, excel.Q + 'v').text = str(value)
            raw = excel.patch_cells(raw, transform=cache)
            if cdata:
                plain = ('>' + formula + '</f>').encode()
                self.assertIn(plain, raw)
                raw = raw.replace(plain, ('><![CDATA[' + formula + ']]></f>').encode())
            p.put(part, raw)
            if name:
                excel.local_operation(p, dict(op='defined_name', name='BrokenRef', formula='#REF!'))
            source = self.root / 'ref-engine-source.xlsx'
            p.save(source)
            return source
        finally:
            p.close()

    def test_uno_ref_error_type_is_four(self):
        source = self.ref_source('ERROR.TYPE(#REF!)', 4)
        output = self.root / 'ref-error-type.xlsx'
        excel.recalculate(source, output)
        excel.verify(source, output, {'checks': [dict(sheet='Ghi chú', cell='Z1', value=4,
                                                    formula='ERROR.TYPE(#REF!)')]})

    def test_uno_ref_cdata_and_range_recalculate(self):
        for formula, cdata in [('ERROR.TYPE(#REF!)', True), ('ERROR.TYPE(A1:#REF!)', False)]:
            with self.subTest(formula=formula, cdata=cdata):
                source = self.ref_source(formula, 4, cdata=cdata)
                output = self.root / 'ref-recalc.xlsx'
                excel.recalculate(source, output)
                excel.verify(source, output, {'checks': [dict(sheet='Ghi chú', cell='Z1', value=4,
                                                            formula=formula)]})

    def test_uno_ref_insert_keeps_valid_formula_and_global_name(self):
        source = self.ref_source('IFERROR(SUM(#REF!),7)', 7, name=True)
        output = self.root / 'ref-insert.xlsx'
        spec = {'operations': [dict(op='insert_rows', sheet='Ghi chú', index=1)],
                'checks': [dict(sheet='Ghi chú', cell='Z2', value=7)]}
        excel.edit(source, output, spec)
        excel.verify(source, output, spec)
        p = excel.Package(output)
        try:
            formula = next(f for a, _, f, _, _ in excel.scan_cells(p, p.sheet('Ghi chú')) if a == 'Z2')
            self.assertEqual(formula, 'IFERROR(SUM(#REF!),7)')
            names = [n for n in excel.xml(p.read('xl/workbook.xml')).iter(excel.Q + 'definedName')
                     if n.get('name') == 'BrokenRef']
            self.assertEqual([(dict(n.attrib), n.text) for n in names], [({'name': 'BrokenRef'}, '#REF!')])
        finally:
            p.close()

    def test_uno_rows_ref_cache_mismatch_refused(self):
        source = self.ref_source('ROWS(#REF!)', '#REF!', 'e')
        for operations in ([], [dict(op='insert_rows', sheet='Ghi chú', index=1)]):
            with self.subTest(structural=bool(operations)), self.assertRaisesRegex(ValueError, 'Z[12].*cache'):
                excel.run_uno(source, self.root / 'ref-rows-refused.xlsx', operations)

    def test_08_self_closing_row_and_namespace(self):
        raw = (
            b'<worksheet xmlns="'
            + excel.NS.encode()
            + b'" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"><sheetData><row r="1"/><row r="2" x14ac:dyDescent="0.2"><c r="A2"><v>9</v></c></row></sheetData></worksheet>'
        )
        out = excel.patch_cells(raw, {"B1": 2, "A2": 8})
        root = E.fromstring(out)
        rows = root.find(excel.Q + "sheetData")
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[1].find(excel.Q + "c/" + excel.Q + "v").text, "8")
        self.assertEqual(excel.translate_formula("='Q1'!A1+A$1+$A1+\"A1\"", 1, 1), "='Q1'!B2+B$1+$A2+\"A1\"")

    def test_09_risky_archive_and_shared_formulas(self):
        for name in [
            "xl/vbaProject.bin",
            "_xmlsignatures/sig1.xml",
            "xl/connections.xml",
            "xl/externalLinks/externalLink1.xml",
        ]:
            out = self.root / ("unsafe-" + str(len(list(self.root.iterdir()))) + ".xlsx")
            p = excel.Package(self.source)
            p.put(name, b"<x/>")
            p.save(out)
            p.close()
            with self.subTest(name=name), self.assertRaises(ValueError):
                excel.recalculate(out, self.root / "never.xlsx")
        p = excel.Package(self.source)
        part = p.sheet("Ngân sách")
        p.put(part, p.read(part).replace(b"<f>", b'<f t="shared" si="0">', 1))
        out = self.root / "shared.xlsx"
        p.save(out)
        p.close()
        with self.assertRaises(ValueError):
            excel.edit(
                out,
                self.root / "never.xlsx",
                {"operations": [{"op": "set_cells", "sheet": "Ngân sách", "cells": {"B4": 2}}]},
            )

    def test_shared_formula_group_boundaries(self):
        raw = (
            f'<worksheet xmlns="{excel.NS}"><sheetData><row r="1">'
            '<c r="B1"><f t="shared" si="0" ref="B1:D1">A1+1</f></c>'
            '<c r="D1"><f t="shared" si="0"/></c></row></sheetData></worksheet>'
        ).encode()
        excel.check_shared_targets(raw, {"A1": 5, "E1": 6})
        for address in ("B1", "C1", "D1"):
            with self.subTest(address=address), self.assertRaises(ValueError):
                excel.check_shared_targets(raw, {address: 0})

    def test_table_does_not_destroy_formula_headers(self):
        for fields in ({}, {"headers": ["Total"]}):
            with self.subTest(fields=fields), self.assertRaisesRegex(ValueError, "tiêu đề table"):
                self.edit([dict(op="table", sheet="Ngân sách", range="B7:B9", name="Totals", **fields)])

    def test_edit_beside_shared_formula_recalculates_followers(self):
        book = excel.Package(self.source)
        part = book.sheet("Ngân sách")
        sheet = E.fromstring(excel.patch_cells(book.read(part), {"D4": 0, "D5": 0}))
        for address in ("D4", "D5"):
            cell = sheet.find(f'.//{excel.Q}c[@r="{address}"]')
            f = E.Element(excel.Q + "f", t="shared", si="1")
            if address == "D4":
                f.set("ref", "D4:D5")
                f.text = "B4*2"
            cell.insert(0, f)
        book.put(part, excel.dump(sheet))
        source = self.root / "valid-shared.xlsx"
        book.save(source)
        book.close()
        output = self.root / "edited-shared.xlsx"
        with self.assertRaisesRegex(ValueError, "shared"):
            excel.edit(
                source,
                output,
                {"operations": [dict(op="table", sheet="Ngân sách", range="D4:D6", name="Totals")]},
            )
        spec = {
            "schema_version": 1,
            "operations": [dict(op="set_cells", sheet="Ngân sách", cells={"B4": 2000, "B5": 10})],
            "checks": [
                dict(sheet="Ngân sách", cell="D4", value=4000),
                dict(sheet="Ngân sách", cell="D5", value=20),
            ],
        }
        self.assertTrue(excel.edit(source, output, spec)["recalculated"])
        excel.verify(source, output, spec)
        with zipfile.ZipFile(output) as archive:
            self.assertEqual(archive.read(part).count(b't="shared"'), 2)

    def test_10_no_formulas_still_calculates(self):
        out, receipt = self.edit(
            [
                {"op": "add_sheet", "name": "Trống"},
                {"op": "delete_sheet", "sheet": "Ngân sách"},
                {"op": "set_cells", "sheet": "Trống", "cells": {"A1": 1}},
            ]
        )
        self.assertTrue(receipt["recalculated"])
        self.assertEqual(receipt["phases"][-1]["engine"]["calculate_all"], True)

    def test_11_copy_range_dates_object_updates(self):
        png = self.root / "object.png"
        from PIL import Image

        Image.new("RGB", (4, 4), "blue").save(png)
        original, _ = self.edit(
            [
                {
                    "op": "set_range",
                    "sheet": "Ghi chú",
                    "start": "A15",
                    "values": [["Tên", "Giá trị"], ["Một", 1], ["Hai", 2], ["Ba", 3]],
                },
                {"op": "table", "sheet": "Ghi chú", "range": "A15:B17", "name": "ObjectTable"},
                {
                    "op": "chart",
                    "sheet": "Ghi chú",
                    "cell": "L2",
                    "type": "line",
                    "title": "Cũ",
                    "series": [{"name": "Cũ", "values": "'Ghi chú'!$B$16:$B$17"}],
                },
                {"op": "image", "sheet": "Ghi chú", "cell": "L20", "path": str(png)},
                {"op": "comment", "sheet": "Ghi chú", "cell": "D6", "text": "Ghi chú"},
            ]
        )
        output = self.root / "updated-objects.xlsx"
        spec = {
            "operations": [
                {
                    "op": "copy_range",
                    "sheet": "Ngân sách",
                    "range": "A4:B7",
                    "destination": "E10",
                    "target_sheet": "Ghi chú",
                },
                {"op": "set_cells", "sheet": "Ghi chú", "cells": {"K1": {"date": "2028-01-01"}}},
                {
                    "op": "update_table",
                    "sheet": "Ghi chú",
                    "name": "ObjectTable",
                    "range": "A15:B18",
                    "style": "TableStyleLight1",
                },
                {
                    "op": "update_chart",
                    "sheet": "Ghi chú",
                    "index": 1,
                    "title": "Mới",
                    "series": [{"name": "Mới", "values": "'Ghi chú'!$B$16:$B$18"}],
                },
                {"op": "replace_image", "sheet": "Ghi chú", "index": 1, "path": str(png)},
                {"op": "remove_comment", "sheet": "Ghi chú", "cell": "D6"},
            ]
        }
        excel.edit(original, output, spec)
        excel.verify(original, output, spec)
        w = self.reader(output)
        sh = w["Ghi chú"]
        self.assertEqual(sh["F13"].value, "=SUM(F10:F11)")
        self.assertEqual(sh["K1"].value.year, 2028)
        self.assertEqual(sh.tables["ObjectTable"].ref, "A15:B18")
        self.assertEqual(sh["D6"].comment, None)
        self.assertEqual(sh._charts[0].series[0].val.numRef.f, "'Ghi chú'!$B$16:$B$18")
        self.assertEqual(len(sh._images), 1)
        w.close()
        removed = self.root / "removed-objects.xlsx"
        spec = {
            "operations": [
                {"op": "remove_table", "sheet": "Ghi chú", "name": "ObjectTable"},
                {"op": "remove_chart", "sheet": "Ghi chú", "index": 1},
                {"op": "remove_image", "sheet": "Ghi chú", "index": 1},
            ]
        }
        excel.edit(output, removed, spec)
        excel.verify(output, removed, spec)
        w = self.reader(removed)
        self.assertFalse(w["Ghi chú"].tables)
        self.assertFalse(w["Ghi chú"]._charts)
        self.assertFalse(w["Ghi chú"]._images)
        w.close()

    def test_cache_types_order_and_unchanged_rows(self):
        untouched = b'<row r="2"><c r="A2" s="2"><v>7</v></c></row>'
        raw = (
            b'<row r="1"><c r="A1" s="3"><f>1</f><extLst/></c>'
            b'<c r="B1" t="str"><f>2</f><v>stale</v></c>'
            b'<c r="C1"><f>3</f><v>0</v></c><c r="D1"><f>4</f></c></row>' + untouched
        )
        values = {"A1": False, "B1": 0, "C1": "", "D1": "Đúng & đủ"}
        result, count = excel._cache_rows(raw, {a: (v, True) for a, v in values.items()}, "Test")
        self.assertEqual(count, 4)
        self.assertTrue(result.endswith(untouched))
        row = excel.fragment(result)
        self.assertEqual(row[0].get("s"), "3")
        self.assertEqual([E.QName(e).localname for e in row[0]], ["f", "v", "extLst"])
        for cell in row:
            expected = values[cell.get("r")]
            self.assertIs(type(excel.cell_value(cell)), type(expected))
            self.assertEqual(excel.cell_value(cell), expected)

    def test_unmatched_cache_fails_closed(self):
        raw = b'<row r="1"><c r="A1"><f>1</f><v>5</v></c></row>'
        for caches in ({}, {"A1": (None, False)}, {"B2": (2, True)}):
            with self.subTest(caches=caches), self.assertRaises(ValueError):
                excel._cache_rows(raw, caches, "Test")

    def test_uno_boolean_formulas_leave_literals_untouched(self):
        raw = b'<row r="1"><c r="A1" t="b"><v>1</v></c><c r="B1"><f>1</f></c></row>'
        result, count = excel._cache_rows(raw, {"A1": (True, True), "B1": (1, True)}, "Test")
        self.assertEqual(count, 1)
        self.assertIn(b'<c r="A1" t="b"><v>1</v></c>', result)

    def test_duplicate_cell_values_rejected(self):
        p = excel.Package(self.source)
        try:
            part = p.sheet("Ngân sách")
            p.put(part, p.read(part).replace(b"<v>1950.5</v>", b"<v>1</v><v>2</v>"))
            with self.assertRaisesRegex(ValueError, "nhiều giá trị"):
                list(excel.scan_cells(p, part))
        finally:
            p.close()

    def test_12_external_formula_and_empty_numeric_cache(self):
        with self.assertRaises(ValueError):
            self.edit(
                [
                    {
                        "op": "set_formula",
                        "sheet": "Ghi chú",
                        "range": "K1",
                        "formula": '=WEBSERVICE("https://example.com")',
                    }
                ]
            )
        p = excel.Package(self.source)
        part = p.sheet("Ngân sách")
        raw = p.read(part)
        raw = raw.replace(b"<v>1950.5</v>", b"<v/>")
        p.put(part, raw)
        out = self.root / "empty-cache.xlsx"
        p.save(out)
        p.close()
        with self.assertRaises(ValueError):
            excel.verify(None, out, None)


if __name__ == "__main__":
    unittest.main()
