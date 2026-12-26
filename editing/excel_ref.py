"""Chuẩn bị lỗi tham chiếu cho UNO và chặn các sai khác tính toán đã biết."""
import copy
import io
import re

from openpyxl.formula.tokenizer import Tokenizer, TokenizerError
from . import excel as x

_LEX = re.compile(r"'(?:[^']|'')*'|\"(?:[^\"]|\"\")*\"|#ref!", re.I)
_REF = re.compile(r"(?:(.*)!)?#REF!(\$?[A-Z]{1,3}\$?[1-9][0-9]*)?$", re.I)
_CELL = r'\$?[A-Z]{1,3}\$?[1-9][0-9]*'
# Bộ quét riêng: bỏ qua chuỗi, ngoặc vuông và tên sheet có quote; không phụ thuộc Tokenizer.
# rest là địa chỉ còn sót ngay sau #REF!: ô, vùng, nguyên cột hoặc nguyên hàng.
_SCAN = re.compile(
    r""""(?:[^"]|"")*"|\[(?:'.|[^'\[\]]|\[(?:'.|[^'\[\]])*\])*\]"""
    r"""|(?P<ref>(?:(?P<sheet>'(?:[^']|'')*'|[^\s!'"(),:;+\-*/^&=<>{}\[\]#%@]+)!)?#REF!"""
    rf"(?P<rest>(?:{_CELL}(?::{_CELL})?|\$?[A-Z]{{1,3}}:\$?[A-Z]{{1,3}}|\$?[1-9][0-9]*:\$?[1-9][0-9]*)"
    r"""(?![\w.(\[!]))?)"""
    r"""|'(?:[^']|'')*'""", re.I)
_RISK = {'ROWS', 'COLUMNS', 'TRANSPOSE', 'ISNUMBER', 'COUNT', 'COUNTA'}
_MARKER = re.compile(rb'#ref!', re.I)


def has_ref(raw):
    return b'#' in raw and _MARKER.search(raw) is not None


def main_tag(namespaces, local):
    return b'(?:' + b'|'.join(re.escape((prefix + ':' if prefix else '').encode() + local)
                             for prefix, uri in namespaces.items() if uri == x.NS) + b')'


def tokens(formula):
    # Tokenizer chỉ nhận mã lỗi viết hoa; giữ nguyên text và tên sheet có quote.
    canonical = _LEX.sub(lambda m: '#REF!' if m[0].lower() == '#ref!' else m[0], formula)
    return Tokenizer('=' + canonical.lstrip('=')).items


def operands(formula):
    return [t for t in tokens(formula) if t.type == 'OPERAND' and t.subtype != 'TEXT']


def references(formula):
    """Mọi #REF! nằm ngoài chuỗi và tên sheet."""
    return [m for m in _SCAN.finditer(formula) if m['ref']]


def surviving_address(formula):
    return any(m['rest'] for m in references(formula))


def cache_type(typ):
    return 'str' if typ in {'s', 'str', 'inlineStr'} else typ or 'n'


def rename_error_name(formula, op):
    if op['op'] not in {'rename_sheet', 'delete_sheet'}:
        return formula
    def rename(m):
        owner = m['sheet']
        # Sau dấu ':' là vế phải của một vùng hoặc vùng 3D; giữ nguyên.
        if not owner or formula[:m.start()].endswith(':'):
            return m[0]
        if owner.startswith("'"):
            owner = owner[1:-1].replace("''", "'")
        if owner.casefold() != op['sheet'].casefold():
            return m[0]
        prefix = "'" + op['name'].replace("'", "''") + "'!" if op['op'] == 'rename_sheet' else ''
        return prefix + '#REF!' + (m['rest'] or '')
    return _SCAN.sub(rename, formula)


def risky(formula):
    """Công thức phải đối chiếu cache nguồn: hàm đọc sai nhận trực tiếp #REF!, hoặc không phân tích được."""
    if not references(formula):
        return False
    try:
        tokens(formula)
        # Bỏ địa chỉ còn sót, để #REF!A:B cũng là một toán hạng.
        ts = [t for t in tokens(qualify(formula, 's')) if t.type != 'WHITE-SPACE']
    except (TokenizerError, IndexError, KeyError, ValueError):
        return True
    stack = []
    for i, t in enumerate(ts):
        if t.subtype == 'OPEN':
            stack.append((i, i + 1))
        elif stack and (t.subtype == 'CLOSE' or (t.type == 'SEP' and t.subtype == 'ARG')):
            start, arg = stack[-1]
            if ts[start].type == 'FUNC' and ts[start].value[:-1].upper().split('.')[-1] in _RISK:
                values = ts[arg:i]
                while len(values) >= 3 and values[0].type == values[-1].type == 'PAREN' \
                        and values[0].subtype == 'OPEN' and values[-1].subtype == 'CLOSE':
                    values = values[1:-1]
                if len(values) == 1 and values[0].type == 'OPERAND' \
                        and values[0].subtype != 'TEXT' and _REF.fullmatch(values[0].value):
                    return True
            if t.subtype == 'CLOSE':
                stack.pop()
            else:
                stack[-1] = (start, i + 1)
    return False


def qualify(formula, sheet):
    """Gắn sheet cho #REF! trần; địa chỉ còn sót chỉ dùng để tính cache, nguồn giữ text."""
    prefix = "'" + sheet.replace("'", "''") + "'!"
    def bare(m):
        if not m['ref']:
            return m[0]
        if m['sheet']:
            return m['sheet'] + '!#REF!'
        return ('#REF!' if formula[:m.start()].endswith('!') else prefix + '#REF!')
    return _SCAN.sub(bare, formula)


def prepare(p):
    """Chỉ sửa bản tạm của engine, theo từng fragment f, không dựng DOM sheet."""
    sheet = next(iter(p.sheets()))
    changed = False
    for part in p.sheets().values():
        raw = p.read(part)
        if not has_ref(raw):
            continue
        ns = x.worksheet_namespaces(raw)
        def rewrite(m):
            if not has_ref(m[0]):
                return m[0]
            el = x.fragment(m[0], ns)
            if el.tag != x.Q + 'f' or not el.text or '#REF!' not in el.text.upper():
                return m[0]
            value = qualify(el.text, sheet)
            if value == el.text:
                return m[0]
            el.text = value
            # Giữ prefix/default namespace của fragment độc lập.
            return x.E.tostring(el, encoding='UTF-8')
        updated = re.sub(rb'<(?P<tag>' + main_tag(ns, b'f') + rb')(?=[\s>])[^>]*>'
                         rb'[^<]*(?:<!\[CDATA\[(?s:.*?)\]\]>[^<]*)*</(?P=tag)\s*>', rewrite, raw)
        if updated != raw:
            p.put(part, updated)
            changed = True
    root = x.xml(p.read('xl/workbook.xml'))
    for el in root.findall(f'{x.Q}definedNames/{x.Q}definedName'):
        if el.text and '#REF!' in el.text.upper():
            value = qualify(el.text, sheet)
            if value != el.text:
                el.text = value
                changed = True
    if changed:
        p.put('xl/workbook.xml', x.dump(root))
    return changed


def locations(sheet, address, operations):
    result = [(sheet, address)]
    for op in operations:
        mapped = []
        for name, ref in result:
            kind = op['op']
            if name != op.get('sheet'):
                mapped.append((name, ref))
            elif kind == 'copy_sheet':
                mapped.extend([(name, ref), (op['name'], ref)])
            elif kind == 'rename_sheet':
                mapped.append((op['name'], ref))
            elif kind != 'delete_sheet':
                refs = x.map_reference(ref, op, overwrite=True) if kind.endswith(('rows', 'columns')) else [ref]
                mapped.extend((name, r) for r in refs)
        result = mapped
    return result


def overflow_regions(operations):
    """Truy ngược vùng sẽ tràn ở mỗi lần chèn về vị trí trong sheet nguồn."""
    regions = {}
    for index, op in enumerate(operations):
        if op['op'] not in {'insert_rows', 'insert_columns'}:
            continue
        rows = op['op'].endswith('rows')
        limit = 1048576 if rows else 16384
        start = max(op['index'], limit - op.get('count', 1) + 1)
        boxes = [(op['sheet'], (1, start, 16384, limit) if rows else (start, 1, limit, 1048576))]
        for previous in reversed(operations[:index]):
            kind, owner = previous['op'], previous.get('sheet')
            updated = []
            for sheet, box in boxes:
                if kind in {'copy_sheet', 'rename_sheet'} and sheet == previous['name']:
                    updated.append((owner, box))
                elif (kind in {'rename_sheet', 'delete_sheet'} and sheet == owner) or (
                        kind == 'add_sheet' and sheet == previous['name']):
                    continue
                elif sheet == owner and kind.endswith(('rows', 'columns')):
                    axis = 1 if kind.endswith('rows') else 0
                    lo, hi = box[axis], box[axis + 2]
                    inverse = dict(previous)
                    if kind.startswith('insert_'):
                        inverse['op'] = kind.replace('insert_', 'delete_')
                    elif kind.startswith('delete_'):
                        hi = min(hi, (1048576 if axis else 16384) - previous.get('count', 1))
                        inverse['op'] = kind.replace('delete_', 'insert_')
                    else:
                        inverse['start'], inverse['destination'] = previous['destination'], previous['start']
                    if lo <= hi:
                        for a, b in x.map_axis(lo, hi, inverse, expand=False, overwrite=True, span=False):
                            mapped = list(box)
                            mapped[axis], mapped[axis + 2] = a, b
                            updated.append((sheet, tuple(mapped)))
                else:
                    updated.append((sheet, box))
            boxes = updated
        for sheet, box in boxes:
            regions.setdefault(sheet, []).append(box)
    return regions


def check_edge_content(raw, regions):
    """Chỉ đọc địa chỉ ô; phân tích fragment khi ô nằm trong vùng có thể tràn."""
    ns = x.worksheet_namespaces(raw)
    rows = rb'<(?P<tag>' + main_tag(ns, b'row') + rb')(?=[\s/>])(?P<attrs>[^>]*?)(?:/>|>.*?</(?P=tag)\s*>)'
    headers = re.compile(rb'<(?P<tag>' + main_tag(ns, b'c') + rb')(?=[\s/>])(?P<attrs>[^>]*)>')
    for row in re.finditer(rows, raw, re.S):
        position = re.search(rb'''(?:^|\s)r\s*=\s*(['"])([1-9][0-9]*)\1''', row['attrs'])
        bands = [box for box in regions if position is None or box[1] <= int(position[2]) <= box[3]]
        if not bands:
            continue
        for m in headers.finditer(raw, row.start(), row.end()):
            address = re.search(rb'''(?:^|\s)r\s*=\s*(['"])([A-Z]{1,3}[1-9][0-9]*)\1''', m['attrs'])
            if address is None:
                continue
            cx, cy = x.coord(address[2].decode())
            if not any(a <= cx <= b and r <= cy <= s for a, r, b, s in bands):
                continue
            end = m.end()
            if not m[0].endswith(b'/>'):
                closing = re.compile(rb'</' + re.escape(m['tag']) + rb'\s*>').search(raw, end, row.end())
                end = closing.end()
            c = x.fragment(raw[m.start():end], ns)
            if c.find(x.Q + 'f') is not None or x._value(c, c.get('t'), c.find(x.Q + 'v'), None) is not None:
                raise ValueError('Ánh xạ cấu trúc vượt giới hạn worksheet: ô ' + address[2].decode())


def capture(p, operations):
    caches = {}
    ref_sheets = set()
    strings = None
    edge_regions = overflow_regions(operations)
    for sheet, part in p.sheets().items():
        raw = p.read(part)
        if sheet in edge_regions:
            check_edge_content(raw, edge_regions[sheet])
        if not has_ref(raw):
            continue
        ref_sheets.update(name for name, _ in locations(sheet, 'A1', [op for op in operations
                          if op['op'] in {'copy_sheet', 'rename_sheet', 'delete_sheet'}]))
        shared, arrays = {}, []
        for _, c in x.E.iterparse(io.BytesIO(raw), events=('end',), tag=x.Q + 'c',
                                  resolve_entities=False, no_network=True):
            address = c.get('r')
            f, v = c.find(x.Q + 'f'), c.find(x.Q + 'v')
            formula = f.text or '' if f is not None else ''
            if operations and '#REF!' in formula.upper() and surviving_address(formula):
                raise ValueError('Không đổi cấu trúc công thức #REF!A1 tại ' + sheet + '!' + address)
            risk = '#REF!' in formula.upper() and risky(formula)
            if f is not None and f.get('t') == 'shared':
                if f.text:
                    shared[f.get('si')] = risk
                risk = shared.get(f.get('si'), False)
            if f is not None and f.get('t') == 'array' and risk:
                arrays.append(x.bounds(f.get('ref', address)))
            cx, cy = x.coord(address) if arrays else (0, 0)
            if risk or any(a <= cx <= b and r <= cy <= s for a, r, b, s in arrays):
                if strings is None:
                    strings = x.shared_strings(p)
                value = x._value(c, c.get('t'), v, strings)
                for target in locations(sheet, address, operations):
                    caches[target] = (value, cache_type(c.get('t')),
                                      v is not None and (v.text is not None or c.get('t') == 'str'))
            c.clear()
            while c.getprevious() is not None:
                del c.getparent()[0]
    sheets = list(p.sheets())
    names, other_scopes = [], set()
    for el in x.xml(p.read('xl/workbook.xml')).findall(f'{x.Q}definedNames/{x.Q}definedName'):
        scope = sheets[int(el.get('localSheetId'))] if el.get('localSheetId') is not None else None
        formula = el.text or ''
        if references(formula):
            if operations:
                try:
                    values = operands(formula)
                except (TokenizerError, IndexError, KeyError, ValueError) as e:
                    raise ValueError('Không phân tích được tên chứa #REF!: ' + el.get('name', '')) from e
                if any(t.subtype == 'RANGE' and not (
                        _REF.fullmatch(t.value) and not _REF.fullmatch(t.value)[2]) for t in values):
                    raise ValueError('Tên chứa #REF! trộn tham chiếu sống chưa hỗ trợ: ' + el.get('name', ''))
            names.append((scope, copy.deepcopy(el)))
        else:
            other_scopes.add((scope, el.get('name')))
    for op in operations:
        updated = []
        for scope, el in names:
            if op['op'] == 'copy_sheet' and scope == op.get('sheet'):
                cloned = copy.deepcopy(el)
                cloned.text = rename_error_name(cloned.text,
                    dict(op='rename_sheet', sheet=scope, name=op['name']))
                updated.append((op['name'], cloned))
            if op['op'] == 'delete_sheet' and scope == op.get('sheet'):
                continue
            if op['op'] == 'rename_sheet' and scope == op.get('sheet'):
                scope = op['name']
            el.text = rename_error_name(el.text, op)
            updated.append((scope, el))
        names = updated
        other_scopes = {(name, ident) for scope, ident in other_scopes
                        for name, _ in locations(scope, 'A1', [op])} if op['op'] in {
                            'copy_sheet', 'rename_sheet', 'delete_sheet'} else other_scopes
    return dict(caches=caches, names=names, other_scopes=other_scopes, ref_sheets=ref_sheets)


def validate(p, state, *, structural):
    pending = dict(state['caches'])
    for sheet, part in p.sheets().items():
        raw = p.read(part)
        if sheet not in state['ref_sheets'] and not has_ref(raw):
            continue
        for address, value, formula, typ, has_cache in x.scan_cells(p, part):
            key = (sheet, address)
            if structural and formula and '#REF!' in formula.upper() and surviving_address(formula):
                raise ValueError('Không đổi cấu trúc công thức #REF!A1 tại ' + sheet + '!' + address)
            if formula and '#REF!' in formula.upper() and risky(formula) and key not in state['caches']:
                raise ValueError('Không xác minh được ' + sheet + '!' + address +
                                 ': công thức chứa #REF! không có cache nguồn để đối chiếu')
            if key in pending:
                old, old_type, cached = pending.pop(key)
                if not cached or not has_cache or cache_type(typ) != old_type \
                        or type(old) is not type(value) or old != value:
                    raise ValueError('Không xác minh được ' + sheet + '!' + address +
                                     ': công thức chứa #REF! có cache khác hoặc thiếu cache nguồn')
        if structural:
            for el in x.iter_elements(raw):
                if el.tag in {x.Q + 'f', x.Q + 'formula', x.Q + 'formula1', x.Q + 'formula2',
                              '{http://schemas.microsoft.com/office/excel/2006/main}f'}:
                    reject_lower(el.text or '', sheet)
    if pending:
        sheet, address = next(iter(pending))
        raise ValueError('Thiếu ô đối chiếu công thức #REF!: ' + sheet + '!' + address)
    if structural:
        for el in x.xml(p.read('xl/workbook.xml')).iter(x.Q + 'definedName'):
            reject_lower(el.text or '', el.get('name', ''))
            if '#REF!' in (el.text or '').upper() and surviving_address(el.text):
                raise ValueError('Tên chứa #REF!A1 chưa hỗ trợ: ' + el.get('name', ''))


def reject_lower(formula, owner):
    if any(m[0] != '#REF!' and m[0].lower() == '#ref!' for m in _LEX.finditer(formula)):
        raise ValueError('Engine tạo tên lỗi #ref! trong công thức hoặc tên: ' + owner)


def restore_names(p, state):
    if not state['names']:
        return
    root = x.xml(p.read('xl/workbook.xml'))
    parent = root.find(x.Q + 'definedNames')
    if parent is None:
        parent = x.node('definedNames')
        root.insert(list(root).index(root.find(x.Q + 'sheets')) + 1, parent)
    sheets = list(p.sheets())
    identifiers = {el.get('name') for _, el in state['names']}
    for el in list(parent):
        scope = sheets[int(el.get('localSheetId'))] if el.get('localSheetId') is not None else None
        if el.get('name') in identifiers and (scope, el.get('name')) not in state['other_scopes']:
            parent.remove(el)
    for scope, el in state['names']:
        el = copy.deepcopy(el)
        reject_lower(el.text, el.get('name', ''))
        if scope is not None:
            el.set('localSheetId', str(sheets.index(scope)))
        parent.append(el)
    p.put('xl/workbook.xml', x.dump(root))
