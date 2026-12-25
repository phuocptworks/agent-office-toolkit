"""Hyperlink, bookmark và trường mục lục; chỉ sửa XML thuộc phạm vi được chọn."""

from copy import deepcopy
import re
from urllib.parse import urlsplit

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.text.run import Run
from lxml import etree as E

from .doc_common import keys, string, integer, choice

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def _roots(doc):
    for part in doc.part.package.parts:
        if part.content_type.endswith(('.document.main+xml', '.template.main+xml', '.header+xml',
                                       '.footer+xml', '.footnotes+xml', '.endnotes+xml', '.comments+xml',
                                       '.document.glossary+xml')):
            root = getattr(part, 'element', None)
            if root is None:
                root = E.fromstring(part.blob, E.XMLParser(resolve_entities=False, no_network=True))
            yield part, root


def _name(value):
    name = string(value, True)
    if (len(name) > 40 or not (name[0].isalpha() or name[0] == '_')
            or any(not (c.isalnum() or c == '_') for c in name)):
        raise ValueError('Invalid Word bookmark name (letter/underscore, then letters/digits/underscores; max 40)')
    return name


def bookmark(doc, op, paragraph):
    action = choice(op.get('action', 'add'), {'add', 'rename', 'remove'})
    allowed = {'op', 'action', 'name'} | ({'target'} if action == 'add' else {'new_name'} if action == 'rename' else set())
    keys(op, allowed, {'op', 'name'} | ({'target'} if action == 'add' else {'new_name'} if action == 'rename' else set()))
    name = _name(op['name'])
    roots = list(_roots(doc))
    dirty = set()
    starts = [(part, x) for part, root in roots for x in root.iter(W + 'bookmarkStart')]
    matches = [(part, x) for part, x in starts if x.get(W + 'name', '').casefold() == name.casefold()]
    new_name = _name(op['new_name']) if action == 'rename' else name
    if action in {'add', 'rename'} and any(x.get(W + 'name', '').casefold() == new_name.casefold()
                                            for _, x in starts if action == 'add' or all(x is not m for _, m in matches)):
        raise ValueError('Bookmark name already exists')
    if action == 'add':
        p = paragraph(doc, op['target'])._p
        ids = [int(x.get(W + 'id')) for _, root in roots for x in root.iter(W + 'bookmarkStart', W + 'bookmarkEnd')]
        ident = str(max(ids, default=-1) + 1)
        start, end = OxmlElement('w:bookmarkStart'), OxmlElement('w:bookmarkEnd')
        start.set(W + 'id', ident)
        start.set(W + 'name', name)
        end.set(W + 'id', ident)
        p.insert(1 if p.find(W + 'pPr') is not None else 0, start)
        p.append(end)
        return {}
    if len(matches) != 1:
        raise ValueError('Expected exactly one existing bookmark')
    owner, start = matches[0]
    owner_root = next(root for part, root in roots if part is owner)
    ends = [x for x in owner_root.iter(W + 'bookmarkEnd') if x.get(W + 'id') == start.get(W + 'id')]
    if len(ends) != 1:
        raise ValueError('Bookmark must have exactly one matching end')
    if action == 'remove':
        start.getparent().remove(start)
        ends[0].getparent().remove(ends[0])
    else:
        old_name = start.get(W + 'name')
        # Không để REF/PAGEREF/HYPERLINK field âm thầm trỏ sai sau rename.
        target = re.escape(old_name)
        pattern = re.compile(r'(?:\b(?:REF|PAGEREF|NOTEREF)\s+|\\l\s+)'
                             + r'(?:"' + target + r'"|' + target + r'(?=[\s\\]|$))', re.I)
        for _, root in roots:
            fields = [x.get(W + 'instr', '') for x in root.iter(W + 'fldSimple')]
            fields.append(''.join(x.text or '' for x in root.iter(W + 'instrText')))
            if any(pattern.search(text) for text in fields):
                raise ValueError('Bookmark referenced by field; rename requires field editing')
        start.set(W + 'name', new_name)
        for part, root in roots:
            for x in root.iter(W + 'hyperlink'):
                if not x.get(qn('r:id')) and x.get(W + 'anchor', '').casefold() == old_name.casefold():
                    x.set(W + 'anchor', new_name)
                    dirty.add(part)
    dirty.add(owner)
    for part, root in roots:
        if part in dirty and getattr(part, 'element', None) is None:
            part._blob = E.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    return {}


def _destination(doc, op, part):
    if ('url' in op) == ('bookmark' in op):
        raise ValueError('Supply exactly one of url or bookmark')
    if 'bookmark' in op:
        name = _name(op['bookmark'])
        names = [x.get(W + 'name') for _, root in _roots(doc) for x in root.iter(W + 'bookmarkStart')]
        matches = [n for n in names if n.casefold() == name.casefold()]
        if len(matches) != 1:
            raise ValueError('Bookmark destination must exist and be unique')
        return {W + 'anchor': matches[0]}
    url = string(op['url'], True)
    parsed = urlsplit(url)
    if (parsed.scheme.lower() not in {'http', 'https', 'mailto'} or any(c.isspace() or ord(c) < 32 for c in url)
            or (parsed.scheme.lower() in {'http', 'https'} and not parsed.hostname)
            or (parsed.scheme.lower() == 'mailto' and not parsed.path)):
        raise ValueError('Link URL must use http, https or mailto with a destination')
    return {qn('r:id'): part.relate_to(url, RT.HYPERLINK, is_external=True)}


def _run_piece(run, start, end, total):
    """Cắt theo ký tự nhưng giữ nguyên XML tab/break và run properties."""
    if start == end:
        return None
    clone, offset = deepcopy(run), 0
    for child in list(clone):
        if child.tag != W + 'rPr':
            clone.remove(child)
    for child in run:
        if child.tag == W + 'rPr':
            continue
        value = str(child)
        stop = offset + len(value)
        if (offset < end and stop > start) or (not value and (start <= offset < end or offset == end == total)):
            piece = deepcopy(child)
            if child.tag == W + 't':
                piece.text = value[max(0, start-offset):end-offset]
                if piece.text[:1].isspace() or piece.text[-1:].isspace():
                    piece.set(qn('xml:space'), 'preserve')
            clone.append(piece)
        offset = stop
    return clone


def hyperlink(doc, op, paragraph):
    action = choice(op.get('action', 'add'), {'add', 'update', 'remove'})
    keys(op, {'op', 'action', 'target', 'find', 'occurrence'} | ({'url', 'bookmark'} if action != 'remove' else set()),
         {'op', 'target', 'find'})
    p = paragraph(doc, op['target'])
    find = string(op['find'], True)
    # Chỉ đọc run hiện hành; bỏ deletion và text box.
    def current_runs(node):
        for x in node:
            if x.tag == W + 'r':
                if Run(x, p).text:
                    yield x
            elif x.tag in {W + t for t in ('ins', 'moveTo', 'hyperlink', 'smartTag', 'sdt', 'sdtContent', 'fldSimple')}:
                yield from current_runs(x)
    runs = list(current_runs(p._p))
    text = ''.join(Run(x, p).text for x in runs)
    positions, pos = [], 0
    while (pos := text.find(find, pos)) >= 0:
        positions.append(pos)
        pos += len(find)
    if not positions:
        raise ValueError('Hyperlink text not found')
    if 'occurrence' not in op and len(positions) != 1:
        raise ValueError('Ambiguous hyperlink text; supply occurrence')
    begin = positions[integer(op.get('occurrence', 1), 1, len(positions)) - 1]
    end, offset, selected = begin + len(find), 0, []
    for run in runs:
        value = Run(run, p).text
        stop = offset + len(value)
        if offset < end and stop > begin:
            selected.append((run, max(0, begin-offset), min(len(value), end-offset)))
        offset = stop
    links = []
    selected_nodes = {run for run, _, _ in selected}
    depth = 0
    for node in p._p.iter():
        if node.tag == W + 'r' and depth and node in selected_nodes:
            raise ValueError('Hyperlink selection intersects a field')
        if node.tag == W + 'fldChar':
            kind = node.get(W + 'fldCharType')
            depth = depth + 1 if kind == 'begin' else max(0, depth - 1) if kind == 'end' else depth
    for run, _, _ in selected:
        ancestors = list(run.iterancestors())
        link = next((x for x in ancestors if x.tag == W + 'hyperlink'), None)
        if action == 'add' and link is not None:
            raise ValueError('Text already linked; use update or remove')
        if action != 'add' and link is None:
            raise ValueError('Selected text must be fully linked')
        if link is not None and all(link is not x for x in links):
            links.append(link)
        safe = {W + t for t in ('rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'ptab')}
        if any(x.tag == W + 'fldSimple' for x in ancestors) or any(x.tag not in safe for x in run):
            raise ValueError('Hyperlink selection intersects field, drawing or unsupported run')
    if action != 'add':
        selected_runs = {run for run, lo, hi in selected if lo == 0 and hi == len(Run(run, p).text)}
        if any(run not in selected_runs for link in links for run in link.iter(W+'r')):
            raise ValueError('Select the complete hyperlink text')
    attrs = _destination(doc, op, p.part) if action != 'remove' else {}
    if action == 'add':
        for run, lo, hi in selected:
            value, parent = Run(run, p).text, run.getparent()
            for start, end, linked in ((0, lo, False), (lo, hi, True), (hi, len(value), False)):
                clone = _run_piece(run, start, end, len(value))
                if clone is None:
                    continue
                if linked:
                    link = OxmlElement('w:hyperlink')
                    link.attrib.update(attrs)
                    link.append(clone)
                    run.addprevious(link)
                else:
                    run.addprevious(clone)
            parent.remove(run)
    else:
        for link in links:
            if action == 'update':
                for attr in ('r:id', 'w:anchor', 'w:docLocation'):
                    link.attrib.pop(qn(attr), None)
                link.attrib.update(attrs)
            else:
                for child in list(link):
                    link.addprevious(child)
                link.getparent().remove(link)
    return {}


def toc(doc, op, place):
    keys(op, {'op', 'before', 'min_level', 'max_level'}, {'op', 'before'})
    low = integer(op.get('min_level', 1), 1, 9)
    high = integer(op.get('max_level', 3), low, 9)
    p = OxmlElement('w:p')
    for tag, value in (('fldChar', 'begin'), ('instrText', f' TOC \\o "{low}-{high}" \\h \\z \\u '),
                       ('fldChar', 'separate'), ('fldChar', 'end')):
        run, field = OxmlElement('w:r'), OxmlElement('w:' + tag)
        if tag == 'fldChar':
            field.set(W + 'fldCharType', value)
            if value == 'begin':
                field.set(W + 'dirty', 'true')
        else:
            field.text = value
            field.set(qn('xml:space'), 'preserve')
        run.append(field)
        p.append(run)
    place(doc, p, op['before'])
    settings = doc.settings.element
    update = settings.find(W + 'updateFields')
    if update is None:
        update = OxmlElement('w:updateFields')
        successors = set(('hdrShapeDefaults footnotePr endnotePr compat docVars rsids mathPr attachedSchema '
                          'themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures '
                          'forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary shapeDefaults '
                          'doNotEmbedSmartTags decimalSymbol listSeparator extLst').split())
        following = next((x for x in settings if isinstance(x.tag, str) and E.QName(x).localname in successors), None)
        if following is None:
            settings.append(update)
        else:
            following.addprevious(update)
    update.set(W + 'val', 'true')
    return {'page_numbers': 'available after Word updates fields'}
