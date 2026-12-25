#!/usr/bin/env python3
"""Kiểm cấu trúc qua CLI: dữ liệu tự tạo hoặc --files DANH_SACH.

Chỉ xuất số đếm/loại lỗi; không in đường dẫn, tên sheet hay dữ liệu file thật.
"""
import argparse
import concurrent.futures as cf
import copy
import datetime as dt
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
import warnings
import posixpath
import zipfile
from xml.etree import ElementTree as ET
from collections import Counter
from openpyxl.utils import get_column_letter as cn, column_index_from_string as ci

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
DEADLINE = 0
ENV = {**os.environ, 'OFFICE_MEMORY_MAX': '768M'}


def cli(*args):
    remaining = DEADLINE - time.monotonic()
    if remaining < 2:
        return 'budget_exhausted'
    timeout = max(1, min(12, remaining - 1))
    try:
        p = subprocess.run([sys.executable, '-P', str(ROOT / 'office.py'), *args,
                            '--timeout', str(timeout)], cwd=ROOT, env=ENV,
                           capture_output=True, timeout=timeout + 1)
    except subprocess.TimeoutExpired:
        return 'timeout'
    if p.returncode == 0:
        return 'ok'
    error = (p.stderr + p.stdout).decode('utf-8', 'replace')
    if any(s in error for s in ('Không kết nối', 'NoConnectException', 'Thiếu LibreOffice',
                               'Thiếu Python', 'No module named', 'Operation not permitted',
                               'prlimit:', 'memory limit', 'exceeded', 'timed out', 'timeout',
                               'No such file or directory', 'Cannot allocate memory')):
        return 'environment_or_timeout'
    try:
        return 'refused' if json.loads(p.stderr).get('error') else 'cli_crash'
    except (ValueError, TypeError, AttributeError):
        return 'cli_crash'


def point(n, op, overwrite=False):
    k = op['op']
    if k.startswith('insert_'):
        return n + op.get('count', 1) if n >= op['index'] else n
    if k.startswith('delete_'):
        a, b = op['index'], op['index'] + op.get('count', 1)
        return None if a <= n < b else n - (b - a) if n >= b else n
    if k.startswith('move_'):
        if op['start'] <= n < op['start'] + op['count']:
            return n + op['destination'] - op['start']
        return None if overwrite and op['destination'] <= n < op['destination'] + op['count'] else n
    return n


def interval(a, b, op):
    if op['op'].startswith('delete_'):
        lo, hi = op['index'], op['index'] + op.get('count', 1) - 1
        if lo <= a <= b <= hi:
            return None
        return point(hi + 1 if lo <= a <= hi else a, op), point(lo - 1 if lo <= b <= hi else b, op)
    if op['op'].startswith('move_') and not (op['start'] <= a <= b < op['start'] + op['count']):
        return a, b
    return point(a, op), point(b, op)


ATOM = r'(?:\$?[A-Z]{1,3}\$?[1-9][0-9]*|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[1-9][0-9]*:\$?[1-9][0-9]*)'
REF = re.compile(r"(?<![\w.\[])((?:'(?:[^']|'')+'|[A-Za-z_][\w ]*)!)?(" + ATOM + r'(?:\:\$?[A-Z]{1,3}\$?[1-9][0-9]*)?)(?![\w.(\]])')


def canonical(s):
    if s is None:
        return None
    # Chỉ chuẩn hóa cách quote tên sheet; không bỏ prefix hàm mới.
    return re.sub(r"'([A-Za-z_][A-Za-z_0-9]*)'!", r'\1!', str(s).lstrip('='))


def reference(s, context, op):
    if s is None:
        return None
    k = op['op']
    def sub(m):
        prefix, addr = m[1] or '', m[2]
        sheet = prefix[:-1].strip("'").replace("''", "'") if prefix else context
        target = op.get('sheet')
        if k == 'rename_sheet' and sheet == target:
            return ("'" + op['name'].replace("'", "''") + "'!" if prefix else '') + addr
        if k == 'delete_sheet' and sheet == target and prefix:
            return '#REF!'
        if k not in ('insert_rows', 'delete_rows', 'move_rows', 'insert_columns', 'delete_columns', 'move_columns') or sheet != target:
            return m[0]
        rows = k.endswith('rows')
        ends = addr.split(':')
        # Nguyên hàng/cột không chịu biến đổi ở trục đối diện.
        is_row = all(re.fullmatch(r'\$?\d+', e) for e in ends)
        is_col = all(re.fullmatch(r'\$?[A-Z]+', e) for e in ends)
        if rows and is_col or not rows and is_row:
            return m[0]
        parts = [re.fullmatch(r'(\$?)([A-Z]*)(\$?)(\d*)', e).groups() for e in ends]
        vals = [int(p[3]) if rows else ci(p[1]) for p in parts]
        mapped = interval(vals[0], vals[-1], op)
        if mapped is None:
            return prefix + '#REF!'
        out = []
        for p, n in zip(parts, (mapped[0], mapped[-1]) if len(parts) == 2 else (mapped[0],)):
            out.append(p[0] + p[1] + p[2] + str(n) if rows else p[0] + cn(n) + p[2] + p[3])
        return prefix + ':'.join(out)
    # String literals không phải tham chiếu.
    return canonical(''.join(t if i % 2 else REF.sub(sub, t)
                             for i, t in enumerate(re.split(r'("(?:[^"]|"")*")', str(s)))))


def validation_region(sqref, op=None):
    """Biểu diễn tập ô bằng dải chữ nhật; không bung vùng lớn thành triệu ô."""
    from openpyxl.utils.cell import range_boundaries
    rectangles = []
    for ref in sqref.split():
        x, y, z, w = range_boundaries(ref.replace('$', ''))
        if op is None:
            rectangles.append((x, y, z, w))
            continue
        rows = op['op'].endswith('rows')
        lo, hi = (y, w) if rows else (x, z)
        if op['op'].startswith('move_'):
            cuts = sorted({lo, hi + 1, op['start'], op['start'] + op['count'],
                           op['destination'], op['destination'] + op['count']})
            pieces = [(point(a, op, True), point(b - 1, op, True))
                      for a, b in zip(cuts, cuts[1:]) if lo <= a <= hi]
            pieces = [(a, b) for a, b in pieces if a is not None]
        else:
            piece = interval(lo, hi, op)
            pieces = [] if piece is None else [piece]
        for a, b in pieces:
            rectangles.append((x, a, z, b) if rows else (a, y, b, w))
    if op is not None:
        return ' '.join(cn(x) + str(y) + ':' + cn(z) + str(w) for x, y, z, w in rectangles)
    cuts = sorted({v for x, y, z, w in rectangles for v in (x, z + 1)})
    result = []
    for a, b in zip(cuts, cuts[1:]):
        spans = sorted((y, w) for x, y, z, w in rectangles if x <= a <= z)
        merged = []
        for y, w in spans:
            if merged and y <= merged[-1][1] + 1:
                merged[-1] = (merged[-1][0], max(w, merged[-1][1]))
            else:
                merged.append((y, w))
        spans = tuple(merged)
        if result and result[-1][1] == a - 1 and result[-1][2] == spans:
            result[-1] = (result[-1][0], b - 1, spans)
        elif spans:
            result.append((a, b - 1, spans))
    return tuple(result)


def chart_xml(path):
    """Đọc f từ chart XML gốc, không phụ thuộc serializer của openpyxl."""
    main = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rel = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    chart = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
    drawing = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    with zipfile.ZipFile(path) as package:
        def relationships(part):
            rp = posixpath.dirname(part) + '/_rels/' + posixpath.basename(part) + '.rels'
            if rp not in package.namelist():
                return {}
            return {r.get('Id'): posixpath.normpath(posixpath.join(posixpath.dirname(part), r.get('Target')))
                    if not r.get('Target').startswith('/') else r.get('Target').lstrip('/')
                    for r in ET.fromstring(package.read(rp))}
        parts = relationships('xl/workbook.xml')
        result = {}
        for sheet in ET.fromstring(package.read('xl/workbook.xml')).find(main + 'sheets'):
            part = parts[sheet.get(rel + 'id')]
            sheet_rels = relationships(part)
            records = []
            for el in ET.fromstring(package.read(part)).iter(main + 'drawing'):
                dp = sheet_rels[el.get(rel + 'id')]
                targets = relationships(dp)
                for element in ET.fromstring(package.read(dp)).iter(chart + 'chart'):
                    cp = targets[element.get(rel + 'id')]
                    root = ET.fromstring(package.read(cp))
                    literals = {id(v): '"' + (v.text or '').replace('"', '""') + '"'
                                for tx in root.iter(chart + 'tx') for v in tx.findall(chart + 'v')}
                    refs = [literals[id(e)] if id(e) in literals else canonical(e.text)
                            for e in root.iter() if e.tag == chart + 'f' or id(e) in literals]
                    titles = [e.text for title in root.iter(chart + 'title')
                              for e in title.iter(drawing + 't') if e.text and e.text.strip()]
                    records.append((refs, titles))
            result[sheet.get('name')] = records
        return result


def snapshot(path):
    import openpyxl
    charts = chart_xml(path)
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        w = openpyxl.load_workbook(path, data_only=False, keep_links=True)
    try:
        out = {'order': w.sheetnames, 'epoch': str(w.epoch), 'names': {}, 'sheets': {}}
        out['names'] = {n: canonical(d.attr_text) for n, d in w.defined_names.items()}
        for ws in w:
            s = {'cells': {}, 'merges': sorted(str(r) for r in ws.merged_cells.ranges),
                 'names': {n: canonical(d.attr_text) for n, d in ws.defined_names.items()},
                 'validation': [], 'conditional': [], 'links': {}, 'comments': {},
                 'tables': {}, 'charts': [], 'rows': {}, 'columns': {},
                 'freeze': str(ws.freeze_panes or 'A1'), 'print': canonical(str(ws.print_area or '')),
                 'titles': [canonical(ws.print_title_rows), canonical(ws.print_title_cols)], 'state': ws.sheet_state}
            for c in ws._cells.values():
                if c.value not in (None, ''):
                    v = c.value
                    if c.data_type == 'f':
                        v = ['formula', canonical(v)] if isinstance(v, str) else ['special_formula', str(type(v))]
                    elif isinstance(v, (dt.date, dt.datetime, dt.time)):
                        v = ['date', v.isoformat()]
                    else:
                        v = [c.data_type if c.data_type not in ('inlineStr', 's') else 'text', v]
                    s['cells'][c.coordinate] = v
                if c.hyperlink:
                    h = c.hyperlink
                    s['links'][c.coordinate] = [canonical((h.location or h.target or '').lstrip('#')), h.tooltip or '']
                if c.comment:
                    s['comments'][c.coordinate] = [c.comment.text, c.comment.author]
            for d in ws.data_validations.dataValidation:
                s['validation'].append([str(d.sqref), d.type, d.operator or 'between', canonical(d.formula1), canonical(d.formula2), bool(d.allowBlank), d.error or '', d.prompt or ''])
            for cond, rules in ws.conditional_formatting._cf_rules.items():
                for r in rules:
                    s['conditional'].append([str(cond.sqref), r.type, [canonical(f) for f in (r.formula or [])], bool(r.stopIfTrue), str(r.dxf) if r.dxf else None])
            for name in ws.tables:
                t = ws.tables[name]
                s['tables'][name] = [t.ref, [c.name for c in t.tableColumns]]
            if len(ws._charts) != len(charts[ws.title]):
                raise ValueError('Không ghép được chart XML với worksheet')
            for chart, (refs, titles) in zip(ws._charts, charts[ws.title]):
                a = chart.anchor._from
                s['charts'].append([type(chart).__name__, refs, titles, cn(a.col + 1) + str(a.row + 1)])
            for n, d in ws.row_dimensions.items():
                v = [None if d.height == ws.sheet_format.defaultRowHeight else d.height,
                     bool(d.hidden), d.outlineLevel, bool(d.collapsed)]
                if v != [None, False, 0, False]:
                    s['rows'][str(n)] = v
            for name, d in ws.column_dimensions.items():
                v = [round(d.width, 4) if d.width is not None else None, bool(d.hidden), d.outlineLevel, bool(d.collapsed)]
                for n in range(d.min or ci(name), (d.max or ci(name)) + 1):
                    s['columns'][str(n)] = v
            for key in ('validation', 'conditional', 'charts'):
                s[key].sort(key=repr)
            out['sheets'][ws.title] = s
        return out
    finally:
        w.close()


def model(before, op):
    b = copy.deepcopy(before)
    kind, target = op['op'], op.get('sheet')
    if kind in ('add_sheet', 'copy_sheet'):
        name = op['name']
        if kind == 'copy_sheet':
            b['sheets'][name] = copy.deepcopy(b['sheets'][target])
        else:
            b['sheets'][name] = copy.deepcopy(EMPTY)
        b['order'].insert(op.get('index', len(b['order']) + 1) - 1, name)
    elif kind == 'reorder_sheet':
        b['order'].remove(target)
        b['order'].insert(op['index'] - 1, target)
    elif kind == 'rename_sheet':
        b['sheets'][op['name']] = b['sheets'].pop(target)
        b['order'][b['order'].index(target)] = op['name']
    elif kind == 'delete_sheet':
        b['sheets'].pop(target)
        b['order'].remove(target)
    for n in b['names']:
        b['names'][n] = reference(b['names'][n], '', op)
    for name, s in b['sheets'].items():
        affected = name == target and kind.endswith(('rows', 'columns'))
        def ref(v):
            if isinstance(v, dict) and v == {'deleted_rows': True}:
                return v
            if kind == 'copy_sheet' and name == op['name']:
                return reference(v, name, {'op': 'rename_sheet', 'sheet': target, 'name': name})
            return reference(v, target if kind == 'rename_sheet' and name == op['name'] else name, op)
        def address(v):
            return ref(v) if affected else v
        for key in ('cells', 'comments', 'links'):
            s[key] = {address(a): v for a, v in s[key].items() if address(a) != '#REF!'}
        for a, value in s['cells'].items():
            if value[0] == 'formula':
                value[1] = ref(value[1])
        s['names'] = {n: ref(v) for n, v in s['names'].items()}
        s['print'] = ref(s['print'])
        s['titles'] = [ref(v) for v in s['titles']]
        if affected and kind == 'delete_rows' and s['titles'][0] == '#REF!':
            s['titles'][0] = {'deleted_rows': True}
        merges = [address(v) for v in s['merges']]
        s['merges'] = sorted(v for v in merges if v != '#REF!' and
                             (':' not in v or v.split(':')[0] != v.split(':')[1]))
        s['freeze'] = address(s['freeze'])
        for v in s['validation']:
            v[0], v[3], v[4] = (validation_region(v[0], op) if affected else v[0]), ref(v[3]), ref(v[4])
        for v in s['conditional']:
            v[0], v[2] = address(v[0]), [ref(f) for f in v[2]]
        for v in s['tables'].values():
            v[0] = address(v[0])
        for v in s['charts']:
            v[1], v[3] = [ref(f) for f in v[1]], address(v[3])
        if affected:
            axis = 'rows' if kind.endswith('rows') else 'columns'
            s[axis] = {str(point(int(n), op, True)): v for n, v in s[axis].items() if point(int(n), op, True) is not None}
        for key in ('validation', 'conditional', 'charts'):
            s[key].sort(key=repr)
    return b


EMPTY = {'cells': {}, 'merges': [], 'names': {}, 'validation': [], 'conditional': [],
         'links': {}, 'comments': {}, 'tables': {}, 'charts': [], 'rows': {}, 'columns': {},
         'freeze': 'A1', 'print': '', 'titles': [None, None], 'state': 'visible'}


def differences(expected, actual):
    errors = []
    for key in ('order', 'epoch', 'names'):
        if expected[key] != actual[key]:
            errors.append(key)
    if set(expected['sheets']) != set(actual['sheets']):
        errors.append('sheet_membership')
    for name in set(expected['sheets']) & set(actual['sheets']):
        for key in expected['sheets'][name]:
            a, b = expected['sheets'][name][key], actual['sheets'][name][key]
            if key == 'titles':
                a = [got if want == {'deleted_rows': True} and got in (None, '$1:$1')
                     else want for want, got in zip(a, b)]
            if key == 'validation':
                def normalize(vals):
                    groups = {}
                    for val in vals:
                        groups.setdefault(tuple(val[1:]), []).append(val[0])
                    return sorted([(validation_region(' '.join(refs)), *properties)
                                   for properties, refs in groups.items()], key=repr)
                a, b = normalize(a), normalize(b)
            if a != b:
                errors.append(key)
    return sorted(set(errors))


def fixture(folder):
    from editing import excel
    def cell(r, c, value, formula=False):
        v = {'type': 'formula', 'formula': '=' + value, 'cached': {'type': 'number', 'number': 0}} if formula else {'type': 'number', 'number': value} if isinstance(value, int) else {'type': 'text', 'text': value}
        return {'at': {'row': r - 1, 'col': c - 1}, 'value': v}
    cells = [cell(r, 1, r * 10) for r in range(2, 9)]
    cells += [cell(1, c, 'H' + str(c)) for c in range(1, 4)]
    cells += [cell(2, 2, 'A2+$A$2+A$2+$A2', True), cell(3, 2, 'SUM(A:A)', True), cell(4, 2, 'SUM(2:2)', True), cell(5, 2, '00123'), cell(6, 2, '1E10'), cell(7, 2, '2026-12-24'), cell(2, 7, 'Liên kết')]
    cells += [cell(2, 3, 'A2*2', True), cell(3, 3, 'A3*2', True)]
    # Table ở ngoài vùng dữ liệu A1:I8 để delete không xóa header của table.
    cells += [cell(20, 20, 'Cat'), cell(20, 21, 'Amount'), cell(21, 20, 'a'), cell(21, 21, 2), cell(22, 20, 'b'), cell(22, 21, 3)]
    spec = {'schema_version': 1, 'sheets': [{'name': 'Data', 'mode': 'normal', 'cells': cells}, {'name': 'Ref', 'cells': [cell(1, 1, "'Data'!$A$2", True), cell(2, 1, "SUM('Data'!A2:A8)", True)]}, {'name': 'Spare'}]}
    sp, raw, output = folder / 'create.json', folder / 'raw.xlsx', folder / 'fixture.xlsx'
    sp.write_text(json.dumps(spec), encoding='utf-8')
    status = cli('create', '--format', 'xlsx', '--input', str(sp), '--output', str(raw))
    if status != 'ok':
        raise RuntimeError('fixture_' + status)
    p = excel.Package(raw)
    try:
        ops = [
            {'op': 'defined_name', 'name': 'GlobalArea', 'formula': "'Data'!$A$2:$A$8"},
            {'op': 'defined_name', 'sheet': 'Data', 'name': 'LocalArea', 'formula': "'Data'!$A$2:$A$8"},
            {'op': 'defined_name', 'sheet': 'Ref', 'name': 'LocalArea', 'formula': "'Ref'!$A$1"},
            {'op': 'merge', 'range': 'D4:E4'},
            {'op': 'validation', 'range': 'F2:F8', 'type': 'whole', 'operator': 'between', 'formula1': 'A2', 'formula2': '$A$8'},
            {'op': 'conditional_format', 'range': 'F2:F8', 'formula': 'A2>0', 'style': {'fill': 'FF0000'}},
            {'op': 'hyperlink', 'cell': 'G2', 'target': '#Data!A2'},
            {'op': 'comment', 'cell': 'G3', 'text': 'Ghi chú kiểm thử', 'author': 'QA'},
            {'op': 'table', 'range': 'T20:U22', 'name': 'AuditTable'},
            {'op': 'chart', 'cell': 'W20', 'type': 'column', 'title': 'Kiểm thử', 'series': [{'name': 'Amount', 'values': "'Data'!$U$21:$U$22", 'categories': "'Data'!$T$21:$T$22"}]},
            {'op': 'print_settings', 'area': 'A1:M10', 'repeat_rows': '1:1', 'repeat_columns': 'A:A'},
            {'op': 'freeze_panes', 'cell': 'B2'},
            {'op': 'row_height', 'start': 5, 'end': 5, 'height': 27, 'hidden': True},
            {'op': 'column_width', 'columns': 'E', 'width': 22, 'hidden': True},
        ]
        for op in ops:
            excel.local_operation(p, {'sheet': 'Data', **op} if op['op'] != 'defined_name' else op)
        # Tạo master/follower hợp lệ, sau khi các op cục bộ đã hoàn tất.
        part = p.sheet('Data')
        root = excel.xml(p.read(part))
        for address in ('C2', 'C3'):
            f = root.find(f'.//{excel.Q}c[@r="{address}"]/{excel.Q}f')
            f.attrib.update({'t': 'shared', 'si': '0'})
            if address == 'C2':
                f.set('ref', 'C2:C3')
            else:
                f.text = None
        p.put(part, excel.dump(root))
        p.save(output)
    finally:
        p.close()
    return output


def cases():
    result = []
    for axis in ('rows', 'columns'):
        for kind in ('insert_', 'delete_', 'move_'):
            for pos in ((1, 5, 8) if axis == 'rows' else (1, 5, 9)):
                op = {'op': kind + axis, 'sheet': 'Data'}
                op.update({'start': pos, 'count': 1, 'destination': 30} if kind == 'move_' else {'index': pos})
                result.append(op)
    for pos in (1, 2, 4):
        result += [{'op': 'add_sheet', 'name': 'Added', 'index': pos}, {'op': 'copy_sheet', 'sheet': 'Data', 'name': 'Copied', 'index': pos}]
    for pos, sheet in enumerate(('Data', 'Ref', 'Spare'), 1):
        result += [{'op': 'rename_sheet', 'sheet': sheet, 'name': 'Renamed'}, {'op': 'delete_sheet', 'sheet': sheet}, {'op': 'reorder_sheet', 'sheet': 'Data', 'index': pos}]
    return result


def task(source, ops, folder, number, baseline=None):
    if time.monotonic() >= DEADLINE - 2:
        return {'status': 'budget_exhausted'}
    try:
        d = folder / str(number)
        d.mkdir()
        copied = d / 'source.xlsx'
        shutil.copyfile(source, copied)
        before = baseline if baseline is not None else snapshot(copied)
        real = ops is None
        if real:
            sheet = before['order'][0]
            ops = [{'op': 'insert_rows', 'sheet': sheet, 'index': 2}, {'op': 'delete_rows', 'sheet': sheet, 'index': 2}]
        # File thật lưu/mở lại giữa hai bước, không gộp thành no-op trong một engine.
        current = copied
        batches = [[op] for op in ops] if real else [ops]
        for i, batch in enumerate(batches):
            spec, output = d / f'edit-{i}.json', d / f'output-{i}.xlsx'
            spec.write_text(json.dumps({'schema_version': 1, 'operations': batch}), encoding='utf-8')
            status = cli('edit', '--input', str(current), '--spec', str(spec), '--output', str(output))
            if status != 'ok':
                if output.exists():
                    return {'status': 'failed', 'errors': ['published_after_failure']}
                return {'status': status}
            current = output
        expected = before
        for op in ops:
            expected = model(expected, op)
        actual = snapshot(current)
        errors = []
        for op in ops:
            if op['op'] == 'copy_sheet':
                # Tên table mới do engine cấp, nhưng cấu trúc phải giữ và tên phải duy nhất.
                table_names = [n.casefold() for s in actual['sheets'].values() for n in s['tables']]
                if len(table_names) != len(set(table_names)):
                    errors.append('table_name_collision')
                for state in (expected, actual):
                    s = state['sheets'][op['name']]
                    s['tables'] = {str(i): v for i, v in enumerate(sorted(s['tables'].values(), key=repr))}
        errors += differences(expected, actual)
        return {'status': 'failed' if errors else 'passed', 'errors': errors}
    except Exception as e:
        return {'status': 'harness_error', 'errors': [type(e).__name__]}


def main():
    global DEADLINE
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--files', type=Path, metavar='DANH_SACH',
                        help='File UTF-8, mỗi dòng một đường dẫn XLSX; chỉ sửa bản sao tạm')
    args = parser.parse_args()
    started = time.monotonic()
    DEADLINE = started + 86
    report = {'mode': 'files' if args.files else 'synthetic', 'max_parallel_cli': 3}
    with tempfile.TemporaryDirectory(prefix='office-structure-') as temp:
        folder = Path(temp)
        try:
            if args.files:
                paths = [Path(s.strip()) for s in args.files.read_text(encoding='utf-8').splitlines() if s.strip()]
                paths = [p if p.is_absolute() else args.files.resolve().parent / p for p in paths]
                if not paths or any(p.suffix.lower() != '.xlsx' or not p.is_file() for p in paths):
                    raise ValueError('Danh sách XLSX không hợp lệ')
                jobs = [(p, None, None) for p in paths]
            else:
                source = fixture(folder)
                baseline = snapshot(source)
                if not baseline['sheets']['Data']['charts'][0][1]:
                    raise ValueError('Fixture thiếu chart reference')
                jobs = [(source, [op], baseline) for op in cases()]
            with cf.ThreadPoolExecutor(max_workers=3) as pool:
                futures = [pool.submit(task, path, ops, folder, i, baseline)
                           for i, (path, ops, baseline) in enumerate(jobs)]
                rows = [f.result() for f in futures]
            report['counts'] = dict(Counter(r['status'] for r in rows))
            report['error_types'] = dict(Counter(e for r in rows for e in r.get('errors', [])))
            report['compared'] = sum(r['status'] in ('passed', 'failed') for r in rows)
            report['status'] = ('failed' if any(r['status'] == 'failed' for r in rows) else
                                'incomplete' if any(r['status'] not in ('passed', 'refused') for r in rows) else
                                'passed' if report['compared'] else 'refused_only')
        except Exception as e:
            report.update(status='harness_error', error_types={type(e).__name__: 1})
    report['seconds'] = round(time.monotonic() - started, 3)
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report['status'] in ('passed', 'refused_only') else 1


if __name__ == '__main__':
    raise SystemExit(main())
