"""Ca đọc ô, vùng khai báo khổng lồ và trần RAM của office.py read/run."""

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest import mock
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import limits
from editing.excel_read import read

NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
RNS = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
STYLES = f"""<styleSheet {NS}><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>
<fonts><font><color rgb="FF000000"/></font><font><b/><color rgb="FFFF0000"/></font><font><color theme="1"/><b val="0"/></font></fonts>
<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills>
<cellXfs><xf/><xf fontId="1" fillId="2"/><xf fontId="2" numFmtId="164"/></cellXfs></styleSheet>"""
STRINGS = f"""<sst {NS}><si><t>Đối soát</t></si>
<si><r><rPr><color rgb="FFFF0000"/><b/></rPr><t>đỏ</t></r><r><t xml:space="preserve"> thường</t></r><rPh sb="0" eb="1"><t>PHIÊN ÂM</t></rPh></si></sst>"""
HUGE = """<dimension ref="A1:AME1048576"/><sheetData>
<row r="1"><c r="A1" t="s" s="1"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" s="1"/></row>
<row><c><v>5</v></c><c t="b"><v>1</v></c><c t="e"><v>#N/A</v></c><c t="inlineStr"><is><t>trong ô</t></is></c></row>
<row r="9"><c r="B9" s="2"><f t="shared" ref="B9:B10" si="0">A2*2</f><v>0.5</v></c></row>
<row r="10"><c r="B10"><f t="shared" si="0"/><v>10</v></c></row>
<row r="1048576"><c r="A1048576" s="1"/></row></sheetData><mergeCells><mergeCell ref="A1:A2"/></mergeCells>"""


class ReadTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.dir = Path(self.temp.name)
        self.book = self.dir / "sổ.xlsx"
        self.write()

    def tearDown(self):
        self.temp.cleanup()

    def write(self, extra=None):
        with zipfile.ZipFile(self.book, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in {
                "[Content_Types].xml": "<Types/>",
                "_rels/.rels": "<Relationships/>",
                "xl/workbook.xml": f'<workbook {NS} {RNS}><sheets><sheet name="Lớn" sheetId="1" r:id="a"/>'
                '<sheet name="Ẩn" sheetId="2" state="hidden" r:id="b"/></sheets></workbook>',
                "xl/_rels/workbook.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="a" Target="worksheets/sheet1.xml"/><Relationship Id="b" Target="/xl/worksheets/sheet2.xml"/></Relationships>',
                "xl/styles.xml": STYLES,
                "xl/sharedStrings.xml": STRINGS,
                "xl/worksheets/sheet1.xml": f"<worksheet {NS}>{HUGE}</worksheet>",
                "xl/worksheets/sheet2.xml": f'<worksheet {NS}><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>',
                **(extra or {}),
            }.items():
                z.writestr(name, data)

    def cells(self, **options):
        return {
            (s["name"], c["cell"]): c for s in read(self.book, options)["sheets"] for c in s["cells"]
        }

    def cli(self, *args, **kw):
        return subprocess.run(
            [sys.executable, "-P", str(ROOT / "office.py"), *args], capture_output=True, text=True, timeout=60, **kw
        )

    def test_values_types_and_positions(self):
        got = {k[1]: v["value"] for k, v in self.cells(sheets=["Lớn"]).items()}
        self.assertEqual(
            got,
            {"A1": "Đối soát", "B1": "đỏ thường", "A2": 5, "B2": True, "C2": "#N/A", "D2": "trong ô", "B9": 0.5, "B10": 10},
        )

    def test_cell_reference_wins_when_row_has_no_number(self):
        sheet = f'<worksheet {NS}><sheetData><row><c r="B5"><v>42</v></c><c><v>43</v></c></row><row><c><v>44</v></c></row></sheetData></worksheet>'
        self.write({"xl/worksheets/sheet1.xml": sheet})
        got = {k[1]: v["value"] for k, v in self.cells(sheets=["Lớn"]).items()}
        self.assertEqual(got, {"B5": 42, "C5": 43, "A6": 44})
        self.assertEqual(set(self.cells(range="B5:B5", sheets=["Lớn"])), {("Lớn", "B5")})

    def test_sheet_metadata_separates_declared_and_used(self):
        sheets = read(self.book)["sheets"]
        self.assertEqual(sheets[0]["declared_range"], "A1:AME1048576")
        self.assertEqual(sheets[0]["used_range"], "A1:D10")
        self.assertEqual(sheets[0]["merged"], ["A1:A2"])
        self.assertEqual(sheets[1]["state"], "hidden")

    def test_formulas_and_shared_formula(self):
        cells = self.cells()
        self.assertEqual(cells["Lớn", "B9"]["formula"], "=A2*2")
        self.assertEqual(cells["Lớn", "B10"]["shared_formula_from"], "B9")

    def test_styles_and_rich_text(self):
        cells = self.cells(styles=True)
        a1 = cells["Lớn", "A1"]
        self.assertEqual((a1["color"], a1["bold"], a1["fill"]), ("FF0000", True, "FFFF00"))
        self.assertEqual(
            cells["Lớn", "B1"]["runs"], [{"color": "FF0000", "bold": True, "text": "đỏ"}, {"text": " thường"}]
        )
        b9 = cells["Lớn", "B9"]
        self.assertEqual((b9["color"], b9["number_format"]), ("theme:1", "0.0%"))
        self.assertNotIn("bold", b9)
        self.assertNotIn("color", self.cells()["Lớn", "A1"])

    def test_filters_limit_and_errors(self):
        self.assertEqual(set(self.cells(range="$A$1:b2", sheets=["Lớn"])), {("Lớn", c) for c in ("A1", "B1", "A2", "B2")})
        self.assertEqual(set(self.cells(find="ĐỐI")), {("Lớn", "A1")})
        self.assertEqual(set(self.cells(find="a2*")), {("Lớn", "B9")})
        out = read(self.book, {"limit": 2})
        self.assertEqual((out["matched_cells"], out["returned_cells"], out["truncated"]), (9, 2, True))
        for bad in ({"sheets": ["Không có"]}, {"limit": 0}, {"range": "B2:A1"}):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                read(self.book, bad)

    def test_macro_workbook_is_readable_and_reported(self):
        self.write({"xl/vbaProject.bin": b"code"})
        p = self.cli("read", "--input", str(self.book), "--sheet", "Ẩn")
        self.assertEqual(p.returncode, 0, p.stderr)
        out = json.loads(p.stdout)
        self.assertEqual(out["risks"], ["macros"])
        self.assertEqual(out["content"]["sheets"][0]["cells"], [{"cell": "A1", "value": 7}])

    def test_entity_and_other_formats_refused(self):
        self.write({"xl/sharedStrings.xml": "<!DOCTYPE x><x/>"})
        self.assertNotEqual(self.cli("read", "--input", str(self.book)).returncode, 0)
        other = self.dir / "a.docx"
        other.write_bytes(b"x")
        self.assertNotEqual(self.cli("read", "--input", str(other)).returncode, 0)

    def test_layout_all_fields_and_x14_validation(self):
        sheet = f'''<worksheet {NS} {RNS} xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
<sheetPr><tabColor rgb="FFFF0000"/></sheetPr><sheetViews><sheetView workbookViewId="0" showGridLines="0" zoomScale="125"><pane state="frozen" xSplit="1" ySplit="2" topLeftCell="B3"/></sheetView></sheetViews>
<cols><col min="1" max="2" width="22" hidden="1"/></cols><sheetData><row r="2" ht="30" hidden="1"><c r="A2"><v>1</v></c></row><row r="3" ht="30" hidden="1"/></sheetData>
<dataValidations><dataValidation type="whole" sqref="A2:A9" operator="between"><formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations>
<conditionalFormatting sqref="A2"><cfRule type="cellIs" operator="greaterThan" priority="1"><formula>5</formula></cfRule></conditionalFormatting>
<hyperlinks><hyperlink ref="A2" r:id="link"/><hyperlink ref="B2" location="Lớn!A1"/></hyperlinks>
<pageMargins left="0.2" right="0.3"/><pageSetup orientation="landscape" paperSize="9" fitToWidth="1"/>
<headerFooter><oddHeader>Đầu trang</oddHeader></headerFooter><extLst><ext uri="x"><x14:dataValidations><x14:dataValidation type="list"><x14:formula1><xm:f>DanhMuc</xm:f></x14:formula1><xm:sqref>C2:C8</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>'''
        workbook = f'''<workbook {NS} {RNS}><sheets><sheet name="Lớn" sheetId="1" r:id="a"/></sheets><definedNames><definedName name="DanhMuc">Lớn!$E$1:$E$3</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Lớn!$A$1:$C$9</definedName></definedNames></workbook>'''
        self.write({'xl/workbook.xml': workbook, 'xl/worksheets/sheet1.xml': sheet,
                    'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships><Relationship Id="link" Target="https://example.org" TargetMode="External"/><Relationship Id="note" Type="x/comments" Target="../comments1.xml"/></Relationships>',
                    'xl/comments1.xml': f'<comments {NS}><authors><author>Tác giả</author></authors><commentList><comment ref="A2" authorId="0"><text><t>Ghi chú</t></text></comment></commentList></comments>'})
        data = read(self.book, {'layout': True, 'range': 'A2', 'limit': 1})
        layout = data['sheets'][0]['layout']
        self.assertEqual(layout['tab_color'], 'FF0000')
        self.assertEqual(layout['freeze'], 'B3')
        self.assertEqual(layout['view'], {'showGridLines': 0, 'zoomScale': 125})
        self.assertEqual(layout['columns'], [{'columns': 'A:B', 'width': 22, 'hidden': 1}])
        self.assertEqual(layout['rows'], [{'rows': '2:3', 'height': 30, 'hidden': 1}])
        self.assertEqual(layout['validations'], [{'range': 'A2:A9', 'type': 'whole', 'operator': 'between', 'formula1': '1', 'formula2': '10'}, {'range': 'C2:C8', 'type': 'list', 'formula1': 'DanhMuc'}])
        self.assertEqual(layout['conditional_formats'][0]['formulas'], ['5'])
        self.assertEqual(layout['hyperlinks'], [{'cell': 'A2', 'target': 'https://example.org'}, {'cell': 'B2', 'target': '#Lớn!A1'}])
        self.assertEqual(layout['comments'], [{'cell': 'A2', 'author': 'Tác giả', 'text': 'Ghi chú'}])
        self.assertEqual(layout['print']['area'], 'Lớn!$A$1:$C$9')
        self.assertEqual(layout['print']['orientation'], 'landscape')
        self.assertEqual(layout['print']['header_footer'], {'oddHeader': 'Đầu trang'})
        self.assertEqual(layout['print']['margins'], {'left': 0.2, 'right': 0.3})
        self.assertEqual(data['defined_names'], {'DanhMuc': 'Lớn!$E$1:$E$3'})
        self.assertNotIn('layout', read(self.book)['sheets'][0])

    def test_layout_xml_booleans_are_not_truthy_strings(self):
        self.write({'xl/worksheets/sheet1.xml': f'<worksheet {NS}><sheetViews><sheetView showGridLines="false"/></sheetViews><cols><col min="1" max="1" hidden="true"/></cols><sheetData><row r="1" hidden="false"/></sheetData></worksheet>'})
        layout = read(self.book, {'layout': True})['sheets'][0]['layout']
        self.assertIs(layout['view']['showGridLines'], False)
        self.assertIs(layout['columns'][0]['hidden'], True)
        self.assertIs(layout['rows'][0]['hidden'], False)

    def test_layout_returns_sheet_scoped_defined_names(self):
        workbook = f'<workbook {NS} {RNS}><sheets><sheet name="Lớn" sheetId="1" r:id="a"/></sheets><definedNames><definedName name="Vung" localSheetId="0">Lớn!$A$1:$B$3</definedName></definedNames></workbook>'
        self.write({'xl/workbook.xml': workbook})
        data = read(self.book, {'layout': True})
        self.assertEqual(data['sheets'][0]['layout']['defined_names'], {'Vung': 'Lớn!$A$1:$B$3'})

    def test_layout_handles_missing_comment_text_xml_comments_and_unnumbered_row(self):
        workbook = (
            f'<workbook {NS} {RNS}><sheets><sheet name="Lớn" sheetId="1" r:id="a"/></sheets>'
            '<definedNames><!-- xml comment --><definedName name="Ten">Lớn!$A$10</definedName></definedNames></workbook>'
        )
        sheet = (
            f'<worksheet {NS} {RNS}><sheetData><row ht="30"><c r="A10"><v>1</v></c></row></sheetData>'
            '<headerFooter><!-- xml comment --><oddHeader>Đầu</oddHeader></headerFooter></worksheet>'
        )
        self.write({
            'xl/workbook.xml': workbook,
            'xl/worksheets/sheet1.xml': sheet,
            'xl/worksheets/_rels/sheet1.xml.rels': (
                '<Relationships><!-- xml comment -->'
                '<Relationship Id="c1" Type="x/comments" Target="../comments1.xml"/></Relationships>'
            ),
            'xl/comments1.xml': (
                f'<comments {NS}><authors><author>An</author></authors>'
                '<commentList><comment ref="A10" authorId="5"/></commentList></comments>'
            ),
        })
        data = read(self.book, {'layout': True})
        layout = data['sheets'][0]['layout']
        self.assertEqual(layout['rows'], [{'rows': '10:10', 'height': 30}])
        self.assertEqual(layout['comments'], [{'cell': 'A10', 'author': None, 'text': ''}])
        self.assertEqual(layout['print']['header_footer'], {'oddHeader': 'Đầu'})
        self.assertEqual(data['defined_names'], {'Ten': 'Lớn!$A$10'})

    def test_million_empty_rows_stay_small(self):
        rows = "".join(f'<row r="{i}"/>' for i in range(2, 1048576))
        sheet = f'<worksheet {NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row>{rows}</sheetData></worksheet>'
        self.write({"xl/worksheets/sheet1.xml": sheet})
        code = (
            # VmHWM, không dùng ru_maxrss: Linux cho tiến trình con thừa hưởng ru_maxrss của tiến trình chạy test.
            "import sys; sys.path.insert(0,sys.argv[1]); from editing.excel_read import read;"
            "r=read(sys.argv[2]); peak=next(x for x in open('/proc/self/status') if x.startswith('VmHWM:'));"
            "print(r['matched_cells'], int(peak.split()[1])//1024)"
        )
        p = subprocess.run([sys.executable, "-P", "-c", code, str(ROOT), str(self.book)], capture_output=True, text=True)
        self.assertEqual(p.returncode, 0, p.stderr)
        matched, peak = map(int, p.stdout.split())
        self.assertEqual(matched, 2)
        self.assertLess(peak, 150)


class RunTests(unittest.TestCase):
    cli = ReadTests.cli

    def test_sizes(self):
        self.assertEqual(limits.parse_size("2g"), 2 * 1024**3)
        self.assertIsNone(limits.parse_size("off"))
        for bad in ("", "2", "0G", "1M", "2T", "-1G", "2G -p X=1"):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                limits.parse_size(bad)

    def test_passthrough(self):
        p = self.cli("run", "-", "a b", "--x", input="import sys; print(sys.argv[1:]); sys.exit(7)")
        self.assertEqual((p.returncode, p.stdout.strip()), (7, "['a b', '--x']"))

    @unittest.skipUnless(sys.platform.startswith("linux"), "cần cgroup hoặc prlimit")
    def test_runaway_script_is_stopped(self):
        p = self.cli("run", "--memory", "128M", "-", input="x=[]\nwhile True: x.append(bytearray(1<<20))")
        self.assertNotEqual(p.returncode, 0)
        self.assertRegex(p.stderr, "memory limit|MemoryError")

    def test_timeout_missing_script_and_off(self):
        self.assertIn("timeout", self.cli("run", "--timeout", "0.5", "-", input="import time; time.sleep(30)").stderr)
        self.assertIn("not found", self.cli("run", "/không/có.py").stderr)
        self.assertIn("memory limit", self.cli("run", "--memory", "off", "-", input="").stderr)

    @unittest.skipUnless(sys.platform.startswith("linux"), "Linux")
    def test_fallback_and_no_nesting(self):
        with mock.patch.object(limits, "already_capped", return_value=True):
            self.assertEqual(limits.cap(["x"], 1 << 30), (["x"], "inherited"))
        with mock.patch.object(limits, "already_capped", return_value=False), mock.patch.object(
            limits.shutil, "which", side_effect=lambda n: "/usr/bin/prlimit" if n == "prlimit" else None
        ):
            self.assertEqual(limits.cap(["x"], 1 << 30)[1], "address-space")


if __name__ == "__main__":
    unittest.main()
