"""Independent compact schema v2 checks through the public CLI and native boundary."""
import argparse
import copy
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--binary', type=Path, default=ROOT/'target/release/office-native')
    args = parser.parse_args()
    encoding = 'utf-8' if os.name == 'nt' else None
    temp_root = None if os.name == 'nt' else ROOT/'target'
    spec = json.loads((ROOT/'examples/compact.xlsx.json').read_text(encoding=encoding))
    checks = 0
    with tempfile.TemporaryDirectory(prefix='compact-test-', dir=temp_root) as folder:
        folder = Path(folder)
        source, output = folder/'input.json', folder/'result.xlsx'

        def invoke(data, *, native_kind=None, force=False, raw=None):
            source.write_text(json.dumps(data, ensure_ascii=False) if raw is None else raw, encoding=encoding)
            command = ([str(args.binary.resolve()), native_kind, str(source), str(output)] if native_kind else
                       [sys.executable, '-P', str(ROOT.parent/'office.py'), 'create', '--format', 'xlsx',
                        '--input', str(source), '--output', str(output), *(['--force'] if force else [])])
            return subprocess.run(command, capture_output=True, text=True)

        for mode in ['constant_memory', 'normal']:
            data = copy.deepcopy(spec)
            data['mode'] = mode
            p = invoke(data)
            assert p.returncode == 0 and not p.stderr, p
            receipt = json.loads(p.stdout)
            assert receipt['output'] == str(output) and receipt['backend'] == 'rust_xlsxwriter'
            assert '.office-' not in p.stdout and 'xlsx-compact' not in p.stdout
            with ZipFile(output) as package:
                assert package.testzip() is None
                parts = {name: ET.fromstring(package.read(name)) for name in package.namelist() if name.endswith(('.xml', '.rels'))}
                if mode == 'constant_memory': assert 'xl/sharedStrings.xml' not in parts
            book = load_workbook(output)
            sheet = book['Nhật ký mẫu']
            assert sheet['A1'].value == 'Nhật ký mẫu'
            assert sheet['B2'].value == '=SUM(A1:A2)' and sheet['B4'].value == '=SUM(A3:A4)'
            assert sheet['B3'].value is None and sheet['B3'].has_style
            assert sheet['A4'].value == 99 and sheet['A2'].value == 7
            assert sheet['C2'].value is True and sheet['D4'].value is None and sheet['D4'].has_style
            assert sheet['E3'].value == 'Tiếng Việt 😀' and sheet['B7'].value == 3.25
            assert sheet['A10'].value == 'Sau các khối' and sheet['A6'].value is None
            assert str(sheet.merged_cells) == 'A1:C1'
            assert str(book['Chỉ gộp ô'].merged_cells) == 'A2:B3'
            assert sheet.freeze_panes == 'B2' and abs(sheet.row_dimensions[4].height - 23) <= 0.25
            assert abs(sheet.column_dimensions['A'].width - 18) < .02
            assert sheet.column_dimensions['F'].hidden
            assert [getattr(sheet.page_margins, k) for k in ['left','right','top','bottom','header','footer']] == [.4,.5,.6,.7,.2,.3]
            cell = sheet['B2']
            assert cell.font.name == 'Arial' and cell.font.sz == 12 and cell.font.family == 2 and cell.font.scheme == 'minor'
            assert cell.font.bold and cell.font.italic and cell.font.color.rgb == 'FF123456'
            assert cell.fill.fgColor.rgb == 'FFFFFF00' and cell.border.left.style == 'thin'
            assert cell.border.left.color.rgb == 'FF0000FF'
            assert cell.alignment.horizontal == cell.alignment.vertical == 'center' and cell.alignment.wrap_text
            assert cell.number_format == '0.00'
            assert sheet['A2'].comment.text == 'Ghi chú tiếng Việt' and sheet['A2'].comment.author == 'QA'
            rule = next(iter(sheet.conditional_formatting._cf_rules.values()))[0]
            assert rule.type == 'expression' and rule.formula == ['A2>5']
            assert rule.dxf.fill.fgColor.rgb == 'FF00FF00'
            cached = load_workbook(output, data_only=True)
            assert cached['Nhật ký mẫu']['B2'].value is None
            assert parts['xl/worksheets/sheet1.xml'].find(f"{X}conditionalFormatting").get('sqref') == 'A2:A4'
            output.unlink()
            checks += 1

        # Multirow merges must preserve fixed and template cells on every affected row.
        merged_results = []
        for mode in ['constant_memory', 'normal']:
            merged = {'schema_version': 2, 'mode': mode, 'styles': [{}], 'sheets': [{
                'name': 'Multirow merge', 'margins': [0]*6, 'merges': [[1,1,3,2]],
                'cells': [{'row': 1, 'col': 1, 'style': 0, 'value': 'Merged title'},
                          *[{'row': row, 'col': 3, 'style': 0, 'value': row*11} for row in (1,2,3)]],
                'row_blocks': [{'start_row': 1, 'end_row': 3, 'cells': [
                    {'col': 4, 'style': 0, 'kind': 'formula', 'value': '={row}'}]}]}]}
            p = invoke(merged); assert p.returncode == 0, p
            sheet = load_workbook(output).active
            expected = {'A1': 'Merged title', 'C1': 11, 'C2': 22, 'C3': 33,
                        'D1': '=1', 'D2': '=2', 'D3': '=3'}
            readback = {address: sheet[address].value for address in expected}
            assert readback == expected, (mode, readback)
            assert str(sheet.merged_cells) == 'A1:B3'
            with ZipFile(output) as package:
                xml = ET.fromstring(package.read('xl/worksheets/sheet1.xml'))
                cells = {cell.get('r'): cell for cell in xml.findall(f'.//{X}c')}
                assert set(expected) <= cells.keys(), (mode, cells.keys())
                assert xml.find(f'{X}mergeCells/{X}mergeCell').get('ref') == 'A1:B3'
                for row in (1,2,3):
                    assert cells[f'C{row}'].find(f'{X}v').text == str(row*11)
                    assert cells[f'D{row}'].find(f'{X}f').text == str(row)
            merged_results.append(readback)
            output.unlink()
            checks += 1
        assert merged_results[0] == merged_results[1]

        # String literals, escaped quotes and arrays are preserved; only unquoted markers expand.
        for mode in ['constant_memory', 'normal']:
            quoted_formulas = {
                'A1': ('="{row}"', '="{row}"'),
                'B1': ('={previous}+1', '=0+1'),
                'C1': ('="{row} ""quoted"" {unknown}"&{row}&{previous}',
                       '="{row} ""quoted"" {unknown}"&1&0'),
                'D1': ('=SUM({1,2})+{row}', '=SUM({1,2})+1'),
                'E1': ('=""&{row}', '=""&1'),
                'F1': ('="Tiếng Việt 😀 {row}"&{row}&"{previous}"',
                       '="Tiếng Việt 😀 {row}"&1&"{previous}"'),
            }
            quoted = {'schema_version': 2, 'mode': mode, 'styles': [{}], 'sheets': [{
                'name': 'Quoted formulas', 'margins': [0]*6,
                'cells': [{'row': 2, 'col': 1, 'style': 0, 'kind': 'formula', 'value': '="{id}"'},
                          {'row': 2, 'col': 2, 'style': 0, 'kind': 'formula',
                           'value': '="quoted ""{unknown}"""'},
                          {'row': 2, 'col': 3, 'style': 0, 'value': '={row}'}],
                'row_blocks': [{'start_row': 1, 'end_row': 1, 'cells': [
                    {'col': col, 'style': 0, 'kind': 'formula', 'value': pair[0]}
                    for col, pair in enumerate(quoted_formulas.values(), 1)]}]}]}
            p = invoke(quoted); assert p.returncode == 0, p
            sheet = load_workbook(output).active
            expected = {address: pair[1] for address, pair in quoted_formulas.items()}
            expected.update(A2='="{id}"', B2='="quoted ""{unknown}"""')
            for address, value in expected.items():
                assert sheet[address].value == value, (mode, address, sheet[address].value)
            assert sheet['C2'].value == '={row}' and sheet['C2'].data_type == 's'
            with ZipFile(output) as package:
                xml = ET.fromstring(package.read('xl/worksheets/sheet1.xml'))
                for address, value in expected.items():
                    assert xml.find(f".//{X}c[@r='{address}']/{X}f").text == value[1:]
            output.unlink()
            checks += 1

        # Concrete-only schema 2 and varied cache types must work without blocks.
        plain = {'schema_version': 2, 'styles': [{}], 'sheets': [{'name': 'Plain', 'margins': [0]*6, 'cells': [
            {'row': 1, 'col': 1, 'style': 0, 'value': '=text'},
            {'row': 2, 'col': 1, 'style': 0, 'kind': 'formula', 'value': '=TRUE()', 'cached': True},
            {'row': 2, 'col': 2, 'style': 0, 'kind': 'formula', 'value': '="Có"', 'cached': 'Có'},
            {'row': 2, 'col': 3, 'style': 0, 'kind': 'formula', 'value': '=1/0', 'cached': '#DIV/0!'},
            {'row': 3, 'col': 1, 'style': 0, 'kind': 'formula', 'value': '=SUM({1,2})', 'cached': 3},
            {'row': 3, 'col': 2, 'style': 0, 'kind': 'formula', 'value': '=INDEX({TRUE},1)', 'cached': True},
            {'row': 3, 'col': 3, 'style': 0, 'kind': 'formula', 'value': '=INDEX({FALSE},1)', 'cached': False},
            {'row': 3, 'col': 4, 'style': 0, 'kind': 'formula', 'value': '=INDEX({tRuE},1)', 'cached': True},
            {'row': 3, 'col': 5, 'style': 0, 'kind': 'formula', 'value': '=INDEX({fAlSe},1)', 'cached': False}]}]}
        p = invoke(plain); assert p.returncode == 0, p
        assert load_workbook(output).active['A1'].data_type == 's'
        assert load_workbook(output).active['A3'].value == '=SUM({1,2})'
        for address, value in [('B3','TRUE'), ('C3','FALSE'), ('D3','tRuE'), ('E3','fAlSe')]:
            assert load_workbook(output).active[address].value == '=INDEX({' + value + '},1)'
        cached = load_workbook(output, data_only=True).active
        assert cached['A2'].value is True and cached['B2'].value == 'Có'
        assert cached['A3'].value == 3
        assert cached['B3'].value is True and cached['C3'].value is False
        assert cached['D3'].value is True and cached['E3'].value is False
        assert cached['C2'].value == '#DIV/0!' and cached['C2'].data_type == 'e'
        original = output.read_bytes()
        p = invoke(plain); assert p.returncode != 0 and output.read_bytes() == original
        checks += 2
        output.unlink()

        def bad(name, change, diagnostic=None, *, kind=None, raw=None):
            nonlocal checks
            data = copy.deepcopy(spec)
            change(data)
            output.write_bytes(b'old output')
            p = invoke(data, force=True, raw=raw) if not kind else None
            if not kind:
                assert p.returncode and not p.stdout and 'panicked' not in p.stderr, (name, p)
                if diagnostic: assert diagnostic in p.stderr, (name, p.stderr)
                assert output.read_bytes() == b'old output', name
            output.unlink()
            p = invoke(data, native_kind=kind or 'xlsx-compact', raw=raw)
            assert p.returncode and not p.stdout and 'panicked' not in p.stderr, (name, p)
            assert not output.exists() and not list(folder.glob('.office-*')), (name, p)
            checks += 1

        def first_block(data): return data['sheets'][0]['row_blocks'][0]
        def first_cell(data): return data['sheets'][0]['cells'][0]
        cases = [
            ('wrong schema', lambda d: d.update(schema_version=1)),
            ('unknown top field', lambda d: d.update(unsupported=True)),
            ('unknown block field', lambda d: first_block(d).update(unsupported=True)),
            ('no styles', lambda d: d.update(styles=[])),
            ('no sheets', lambda d: d.update(sheets=[])),
            ('duplicate fixed cell', lambda d: d['sheets'][0]['cells'].insert(1, copy.deepcopy(first_cell(d)))),
            ('unsorted fixed cells', lambda d: d['sheets'][0]['cells'].reverse()),
            ('zero coordinate', lambda d: first_cell(d).update(row=0)),
            ('row out of bounds', lambda d: first_block(d).update(end_row=1048577)),
            ('column out of bounds', lambda d: first_block(d)['cells'][0].update(col=16385)),
            ('bad fixed style', lambda d: first_cell(d).update(style=20)),
            ('bad hidden template style', lambda d: first_block(d)['cells'][0].update(style=20)),
            ('duplicate block column', lambda d: first_block(d)['cells'].append(copy.deepcopy(first_block(d)['cells'][0]))),
            ('overlapping blocks', lambda d: d['sheets'][0]['row_blocks'][1].update(start_row=4)),
            ('inverted blocks', lambda d: first_block(d).update(start_row=5)),
            ('unordered blocks', lambda d: d['sheets'][0]['row_blocks'].reverse()),
            ('bad formula', lambda d: first_block(d)['cells'][1].update(value='A{row}')),
            ('unknown formula template', lambda d: first_block(d)['cells'][1].update(value='=A{last}')),
            ('unknown named template', lambda d: first_block(d)['cells'][1].update(value='=A{unknown}')),
            ('unknown marker after quoted text', lambda d: first_block(d)['cells'][1].update(value='="{row} ""quoted"""&{unknown}')),
            ('unexpanded fixed formula', lambda d: first_cell(d).update(kind='formula',value='=A{row}')),
            ('formula numeric value', lambda d: first_cell(d).update(kind='formula',value=7)),
            ('cached ordinary cell', lambda d: first_cell(d).update(cached=2)),
            ('invalid text XML', lambda d: first_cell(d).update(value='bad\x01')),
            ('font size invalid', lambda d: d['styles'][1].update(font_size=-2)),
            ('RGB overflow', lambda d: d['styles'][1].update(fill=0x1000000)),
            ('font family invalid', lambda d: d['styles'][1].update(font_family=6)),
            ('alignment invalid', lambda d: d['styles'][1].update(horizontal='unsupported')),
            ('negative margin', lambda d: d['sheets'][0]['margins'].__setitem__(0,-1)),
            ('invalid row height', lambda d: d['sheets'][0].update(heights=[[1,410]])),
            ('duplicate column', lambda d: d['sheets'][0]['columns'].append([1,18,False])),
            ('invalid width', lambda d: d['sheets'][0].update(columns=[[1,.1,False]])),
            ('invalid freeze', lambda d: d['sheets'][0].update(freeze=[0,1])),
            ('reversed conditional', lambda d: d['sheets'][0]['conditional'][0].__setitem__(0,'A4:A2')),
            ('invalid conditional reference', lambda d: d['sheets'][0]['conditional'][0].__setitem__(0,'A1:B2:C3')),
            ('overlapping merges', lambda d: d['sheets'][0]['merges'].append([1,2,1,4])),
            ('reversed merge', lambda d: d['sheets'][0].update(merges=[[2,1,1,2]])),
            ('single-cell merge', lambda d: d['sheets'][0].update(merges=[[1,1,1,1]])),
            ('bad comment XML', lambda d: d['sheets'][0]['comments'][0].__setitem__(3,'bad\x00')),
        ]
        for name, change in cases: bad(name, change)
        for number in ['NaN', 'Infinity', '-Infinity', '1e999']:
            raw = json.dumps(spec).replace('"font_size": 12', '"font_size": '+number)
            bad(number, lambda d: None, raw=raw)
        bad('v2 rejected by v1 native', lambda d: None, kind='xlsx')
        print(json.dumps({'pass': True, 'checks': checks, 'modes': ['constant_memory','normal'],
                          'verified': 'openpyxl and ZIP/XML; no source workbook or Excel calculation'}))


if __name__ == '__main__': main()
