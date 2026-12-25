"""Khôi phục ba extension x14 đã kiểm chứng sau ánh xạ cấu trúc."""
import copy
import re
import uuid
from . import excel as x

X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
XQ = '{' + X14 + '}'
MQ = '{http://schemas.microsoft.com/office/excel/2006/main}'
FEATURES = {'conditionalFormattings': 'conditionalFormatting',
            'dataValidations': 'dataValidation', 'sparklineGroups': 'sparklineGroup'}
KNOWN = set(FEATURES) | set(FEATURES.values()) | {
    'id', 'cfRule', 'cfvo', 'dataBar', 'colorScale', 'iconSet', 'customIcon', 'dxf',
    'fillColor', 'borderColor', 'negativeFillColor', 'negativeBorderColor', 'axisColor', 'color',
    'formula1', 'formula2', 'sparklines', 'sparkline', 'colorSeries', 'colorNegative', 'colorAxis',
    'colorMarkers', 'colorFirst', 'colorLast', 'colorHigh', 'colorLow'}
ERROR = 'Không đổi cấu trúc x14 chưa xác minh: LibreOffice có thể làm mất metadata; '


def top_extension_span(raw):
    # extLst là phần tử cuối theo schema; phân biệt extLst lồng trong cfRule/cell.
    stack = []
    for match in re.finditer(rb'</?extLst\b[^>]*>', raw):
        tag = match[0]
        if tag.startswith(b'</'):
            if not stack:
                raise ValueError(ERROR + 'extLst không cân bằng')
            start = stack.pop()
            if not stack and re.fullmatch(rb'\s*</worksheet>\s*', raw[match.end():]):
                return start, match.end()
        elif tag.endswith(b'/>'):
            if not stack and re.fullmatch(rb'\s*</worksheet>\s*', raw[match.end():]):
                return match.start(), match.end()
        else:
            stack.append(match.start())
    return None


def capture(p, part):
    raw = p.read(part)
    if not any(isinstance(e.tag, str) and e.tag.startswith(XQ) for e in x.iter_elements(raw)):
        return None
    span = top_extension_span(raw)
    if span is None:
        raise ValueError(ERROR + 'x14 ngoài extLst hỗ trợ')
    ext = x.fragment(raw[span[0]:span[1]], x.worksheet_namespaces(raw))
    for wrapper in ext:
        if wrapper.tag != x.Q + 'ext' or len(wrapper) != 1 or wrapper[0].tag not in {
                XQ + f for f in FEATURES}:
            raise ValueError(ERROR + 'loại extension chưa hỗ trợ')
        feature = wrapper[0]
        child = FEATURES[x.E.QName(feature).localname]
        if not len(feature) or any(c.tag != XQ + child for c in feature):
            raise ValueError(ERROR + 'cấu trúc feature không hợp lệ')
        regions = list(feature.iter(XQ + 'conditionalFormatting')) + list(feature.iter(XQ + 'dataValidation')) \
            + list(feature.iter(XQ + 'sparkline'))
        if not regions or any(not r.findtext(MQ + 'sqref') for r in regions):
            raise ValueError(ERROR + 'thiếu sqref')
        for e in feature.iter():
            if isinstance(e.tag, str) and x.E.QName(e).namespace not in {x.NS, X14, MQ[1:-1]}:
                raise ValueError(ERROR + 'namespace extension chưa hỗ trợ')
            if isinstance(e.tag, str) and e.tag.startswith(XQ) and x.E.QName(e).localname not in KNOWN:
                raise ValueError(ERROR + 'thành phần x14 chưa hỗ trợ')
    base = [x.fragment(m[0], x.worksheet_namespaces(raw)) for m in re.finditer(
        rb'<conditionalFormatting\b[^>]*(?:/>|>.*?</conditionalFormatting>)', raw, re.S)]
    # id nối x14 với fallback CF được giữ chung, không dựa vào bản LO xuất.
    outside = raw[:span[0]] + raw[span[1]:]
    for m in re.finditer(rb'<conditionalFormatting\b[^>]*(?:/>|>.*?</conditionalFormatting>)', outside, re.S):
        outside = outside.replace(m[0], b'', 1)
    if any(isinstance(e.tag, str) and e.tag.startswith(XQ) for e in x.iter_elements(outside)):
        raise ValueError(ERROR + 'x14 ngoài vùng CF/extLst')
    styles = x.xml(p.read('xl/styles.xml'))
    dxfs = styles.find(x.Q + 'dxfs')
    result = dict(ext=ext, base=base, dxfs=[] if dxfs is None else list(dxfs))
    for root in [ext, *base]:
        for e in root.iter():
            if e.get('dxfId') is not None and not 0 <= int(e.get('dxfId')) < len(result['dxfs']):
                raise ValueError(ERROR + 'dxfId không hợp lệ')
    return result


def map_payload(payload, sheet, op):
    if payload is None:
        return
    target = sheet == op.get('sheet') and op['op'].endswith(('rows', 'columns'))
    # Ánh xạ từng vùng trước công thức, bỏ trọn rule/sparkline đã bị xóa.
    regions = list(payload['ext'].iter(XQ + 'conditionalFormatting')) \
        + list(payload['ext'].iter(XQ + 'dataValidation')) + list(payload['ext'].iter(XQ + 'sparkline'))
    if target:
        for r in regions:
            ref = r.find(MQ + 'sqref')
            refs = [v for old in ref.text.split() for v in x.map_reference(old, op, overwrite=True)]
            if not refs:
                r.getparent().remove(r)
            else:
                ref.text = ' '.join(refs)
        for r in list(payload['base']):
            refs = [v for old in r.get('sqref', '').split()
                    for v in x.map_reference(old, op, overwrite=True)]
            if not refs:
                payload['base'].remove(r)
            else:
                r.set('sqref', ' '.join(refs))
    for root in [payload['ext'], *payload['base']]:
        for el in root.iter():
            if el.tag in {MQ + 'f', x.Q + 'formula'} and el.text:
                mapped = x.map_validation_formula(el.text, sheet, op)
                if '#REF!' in mapped and '#REF!' not in el.text:
                    raise ValueError(ERROR + 'công thức thành #REF!')
                el.text = mapped
    for e in payload['ext'].iter(XQ + 'dataValidations'):
        e.set('count', str(len(e)))
    # Container trống không phải feature cần phục hồi.
    for wrapper in list(payload['ext']):
        feature = wrapper[0]
        if not list(feature.iter(MQ + 'sqref')):
            payload['ext'].remove(wrapper)


def remap_ids(payload):
    if payload is None:
        return
    ids = {}
    def mapped(value):
        if not value:
            return value
        try:
            uuid.UUID(value)
        except ValueError:
            return value
        return ids.setdefault(value, '{' + str(uuid.uuid4()).upper() + '}')
    for root in [payload['ext'], *payload['base']]:
        for el in root.iter():
            if el.tag == XQ + 'id':
                el.text = mapped(el.text)
            for attr, value in list(el.attrib.items()):
                if attr.rsplit('}', 1)[-1].lower() in {'id', 'uid'}:
                    el.set(attr, mapped(value))


def restore(p, part, payload):
    if payload is None:
        return
    payload = copy.deepcopy(payload)
    styles = x.xml(p.read('xl/styles.xml'))
    dxfs = styles.find(x.Q + 'dxfs')
    mapping = {}
    changed_styles = False
    for root in [payload['ext'], *payload['base']]:
        for el in root.iter():
            if el.get('dxfId') is None:
                continue
            old = int(el.get('dxfId'))
            if old not in mapping:
                if dxfs is None:
                    dxfs = x.node('dxfs')
                    successors = {'tableStyles', 'colors', 'extLst'}
                    index = next((i for i, e in enumerate(styles) if x.E.QName(e).localname in successors), len(styles))
                    styles.insert(index, dxfs)
                mapping[old] = len(dxfs)
                dxfs.append(copy.deepcopy(payload['dxfs'][old]))
                changed_styles = True
            el.set('dxfId', str(mapping[old]))
    if changed_styles:
        dxfs.set('count', str(len(dxfs)))
        p.put('xl/styles.xml', x.dump(styles))
    raw = p.read(part)
    span = top_extension_span(raw)
    if span:
        raw = raw[:span[0]] + raw[span[1]:]
    raw = re.sub(rb'<conditionalFormatting\b[^>]*(?:/>|>.*?</conditionalFormatting>)', b'', raw, flags=re.S)
    for root in payload['base']:
        raw = x.set_element(raw, 'conditionalFormatting', root, append=True)
    if len(payload['ext']):
        raw = x.set_element(raw, 'extLst', payload['ext'], append=True)
    p.put(part, raw)
