"""Bảo toàn comment hội thoại; không dùng DOM của worksheet."""

from . import excel as x

TC = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
TQ = '{' + TC + '}'


def thread_parts(p, part):
    _, rels = x.sheet_relationships(p, part)
    return [resolve(part, r.get('Target', '')) for r in rels
            if r.get('Type', '').rsplit('/', 1)[-1] in {'threadedComment', 'threadedComments'}
            and r.get('TargetMode') != 'External']


def resolve(part, target):
    return x.posixpath.normpath(x.posixpath.join(x.posixpath.dirname(part), target)) \
        if not target.startswith('/') else target.lstrip('/')


def validate_package(p):
    seen = set()
    global_ids = set()
    for part in p.sheets().values():
        for path in thread_parts(p, part):
            root = x.xml(p.read(path))
            if root.tag != TQ + 'ThreadedComments':
                raise ValueError('Part comment hội thoại không hợp lệ')
            for c in root:
                if c.tag != TQ + 'threadedComment' or not c.get('id') or not c.get('personId'):
                    raise ValueError('Comment hội thoại thiếu định danh')
                x.coord(c.get('ref'))
            seen.add(path)
        bundle = capture(p, part, strict=False)
        if bundle is not None:
            ids = validate_bundle(bundle)
            if ids & global_ids:
                raise ValueError('ID hội thoại trùng giữa các sheet')
            global_ids.update(ids)
    expected = {n for n in set(p.z.namelist()) | set(p.changed)
                if 'threadedcomments/' in n.lower() and n.endswith('.xml') and p.has(n)}
    if seen != expected:
        raise ValueError('Part comment hội thoại thiếu relationship')


def refuse_comment_edit(p, part, cell):
    for path in thread_parts(p, part):
        if any(c.get('ref') == cell for c in x.xml(p.read(path))):
            raise ValueError('Không ghi hoặc xóa comment tại ô có comment hội thoại')


def _kind(rel):
    return rel.get('Type', '').rsplit('/', 1)[-1]


def capture(p, part, *, strict=True):
    """Chụp trọn bundle nhỏ, chỉ lấy fragment của worksheet."""
    if not thread_parts(p, part):
        return None
    if strict:
        # Google còn lưu text theo ID riêng trong binary, không có địa chỉ để ánh xạ.
        for comment in x.related_parts(p, part, 'comments'):
            _, rels = x.sheet_relationships(p, comment)
            if any(r.get('Type') == 'http://customschemas.google.com/relationships/workbookmetadata'
                   for r in rels):
                raise ValueError('File xuất từ Google Sheets có comment hội thoại và dữ liệu comment riêng (relationship phụ); '
                                 'vẫn sửa được ô, nhưng từ chối đổi hàng, cột và sheet')
    types = x.xml(p.read('[Content_Types].xml'))
    overrides = {n.get('PartName', '').lstrip('/'): n.get('ContentType') for n in types}
    defaults = {n.get('Extension'): n.get('ContentType') for n in types}
    def entries(owner, kinds):
        result = []
        _, rels = x.sheet_relationships(p, owner)
        for rel in rels:
            if _kind(rel) not in kinds:
                continue
            path = resolve(owner, rel.get('Target', ''))
            dep, _ = x.sheet_relationships(p, path)
            if rel.get('TargetMode') == 'External' or (strict and p.has(dep) and len(x.xml(p.read(dep)))):
                raise ValueError('Bundle hội thoại có relationship phụ chưa hỗ trợ')
            ctype = overrides.get(path) or defaults.get(path.rsplit('.', 1)[-1])
            if not ctype:
                raise ValueError('Bundle hội thoại thiếu content type')
            result.append(dict(path=path, attrs=dict(rel.attrib), raw=p.read(path), type=ctype))
        return result
    bundle = dict(parts=entries(part, {'threadedComment', 'threadedComments', 'comments', 'vmlDrawing'}),
                  persons=entries('xl/workbook.xml', {'person', 'persons'}))
    if len([v for v in bundle['parts'] if _kind(v['attrs']) in {'comments', 'vmlDrawing'}]) > 2:
        raise ValueError('Nhiều part note/VML chưa hỗ trợ')
    if strict:
        raw = p.read(part)
        if x.get_element(raw, 'legacyDrawingHF') is not None:
            raise ValueError('VML header/footer cùng bundle hội thoại chưa hỗ trợ')
        legacy = x.get_element(raw, 'legacyDrawing')
        vml = [e for e in bundle['parts'] if _kind(e['attrs']) == 'vmlDrawing']
        if bool(legacy is not None) != bool(vml) or (vml and legacy.get('{' + x.REL + '}id') != vml[0]['attrs']['Id']):
            raise ValueError('VML hội thoại thiếu liên kết legacyDrawing')
    validate_bundle(bundle)
    return bundle


def validate_bundle(bundle):
    persons = set()
    for entry in bundle['persons']:
        root = x.xml(entry['raw'])
        if root.tag != TQ + 'personList':
            raise ValueError('persons không hợp lệ')
        for person in root:
            ident = person.get('id')
            if not ident or ident in persons:
                raise ValueError('persons thiếu hoặc trùng id')
            persons.add(ident)
    comments = {}
    for entry in bundle['parts']:
        if _kind(entry['attrs']) not in {'threadedComment', 'threadedComments'}:
            continue
        root = x.xml(entry['raw'])
        if root.tag != TQ + 'ThreadedComments':
            raise ValueError('Part hội thoại không hợp lệ')
        for c in root:
            ident = c.get('id')
            if c.tag != TQ + 'threadedComment' or not ident or ident in comments:
                raise ValueError('Hội thoại thiếu hoặc trùng id')
            x.coord(c.get('ref'))
            if c.get('personId') not in persons:
                raise ValueError('Hội thoại thiếu person')
            for el in c.iter():
                if el.get('personId') and el.get('personId') not in persons:
                    raise ValueError('Mention thiếu person')
            comments[ident] = c
    roots = {}
    for ident, c in comments.items():
        seen = {ident}
        while c.get('parentId'):
            parent = c.get('parentId')
            if parent not in comments or parent in seen or comments[parent].get('ref') != c.get('ref'):
                raise ValueError('Chuỗi hội thoại parentId không hợp lệ')
            seen.add(parent)
            c = comments[parent]
        ref = c.get('ref')
        if ref in roots and roots[ref] != c.get('id'):
            raise ValueError('Nhiều gốc hội thoại tại một ô')
        roots[ref] = c.get('id')
    for entry in bundle['parts']:
        if _kind(entry['attrs']) == 'comments':
            root = x.xml(entry['raw'])
            authors = root.find(x.Q + 'authors')
            for c in root.findall(f'{x.Q}commentList/{x.Q}comment'):
                try:
                    index = int(c.get('authorId'))
                    if index < 0 or authors is None:
                        raise ValueError('authorId không hợp lệ')
                    author = authors[index].text or ''
                except (TypeError, IndexError, ValueError):
                    raise ValueError('Note hội thoại thiếu author') from None
                if author.startswith('tc=') and roots.get(c.get('ref')) != author[3:]:
                    raise ValueError('Note tc id không khớp gốc hội thoại')
    return set(comments)


def remap_ids(bundle):
    import uuid
    ids = {old: '{' + str(uuid.uuid4()).upper() + '}' for old in validate_bundle(bundle)}
    for entry in bundle['parts']:
        kind = _kind(entry['attrs'])
        root = x.xml(entry['raw'])
        if kind in {'threadedComment', 'threadedComments'}:
            for c in root:
                c.set('id', ids[c.get('id')])
                if c.get('parentId'):
                    c.set('parentId', ids[c.get('parentId')])
        elif kind == 'comments':
            for author in root.findall(f'{x.Q}authors/{x.Q}author'):
                if (author.text or '').startswith('tc='):
                    author.text = 'tc=' + ids[author.text[3:]]
        else:
            continue
        entry['raw'] = x.dump(root)
    validate_bundle(bundle)


def map_bundle(bundle, op):
    if bundle is None:
        return
    for entry in bundle['parts']:
        root = x.xml(entry['raw'])
        kind = _kind(entry['attrs'])
        if kind in {'threadedComment', 'threadedComments', 'comments'}:
            parent = root.find(x.Q + 'commentList') if kind == 'comments' else root
            for c in list(parent):
                mapped = x.map_reference(c.get('ref'), op, overwrite=True)
                if not mapped:
                    parent.remove(c)
                elif len(mapped) != 1:
                    raise ValueError('Ánh xạ hội thoại không duy nhất')
                else:
                    c.set('ref', mapped[0])
        elif kind == 'vmlDrawing':
            vq, eq = '{urn:schemas-microsoft-com:vml}', '{urn:schemas-microsoft-com:office:excel}'
            for shape in root.findall(vq + 'shape'):
                cd = shape.find(eq + 'ClientData')
                if cd is None or cd.get('ObjectType') != 'Note':
                    raise ValueError('VML có shape ngoài note chưa hỗ trợ')
                row, col = cd.find(eq + 'Row'), cd.find(eq + 'Column')
                if row is None or col is None:
                    raise ValueError('VML note thiếu tọa độ')
                oldx, oldy = int(col.text) + 1, int(row.text) + 1
                mapped = x.map_reference(x.col_name(oldx) + str(oldy), op, overwrite=True)
                if not mapped:
                    root.remove(shape)
                    continue
                nx, ny = x.coord(mapped[0])
                row.text, col.text = str(ny - 1), str(nx - 1)
                anchor = cd.find(eq + 'Anchor')
                if anchor is not None:
                    values = [int(v.strip()) for v in (anchor.text or '').split(',')]
                    if len(values) != 8:
                        raise ValueError('VML Anchor chưa hỗ trợ')
                    for i, delta, limit in ((0, nx-oldx, 16384), (4, nx-oldx, 16384),
                                             (2, ny-oldy, 1048576), (6, ny-oldy, 1048576)):
                        values[i] += delta
                        if not 0 <= values[i] < limit:
                            raise ValueError('VML Anchor vượt giới hạn')
                    anchor.text = ', '.join(map(str, values))
        entry['raw'] = x.dump(root)
    validate_bundle(bundle)


def _attach(p, owner, entry, path):
    p.put(path, entry['raw'])
    x.content_type(p, path, entry['type'])
    relpath, rels = x.sheet_relationships(p, owner)
    used = {r.get('Id') for r in rels}
    index = 1
    while 'rIdToolkit' + str(index) in used:
        index += 1
    rid = 'rIdToolkit' + str(index)
    attrs = {**entry['attrs'], 'Id': rid,
             'Target': x.posixpath.relpath(path, x.posixpath.dirname(owner))}
    x.E.SubElement(rels, '{' + x.PKG + '}Relationship', attrs)
    p.put(relpath, x.dump(rels))
    return rid


def restore_all(p, states):
    """Bỏ bundle engine đã chuyển đổi rồi khôi phục từ nguồn đã ánh xạ."""
    global_ids = set()
    bundles = [s.get('threaded') for s in states.values() if s.get('threaded') is not None]
    for bundle in bundles:
        ids = validate_bundle(bundle)
        if ids & global_ids:
            raise ValueError('ID hội thoại trùng giữa các sheet')
        global_ids.update(ids)
    # Engine có thể tạo các part hội thoại mồ côi; bỏ cả override của chúng.
    types = x.xml(p.read('[Content_Types].xml'))
    for entry in list(types):
        if entry.get('ContentType') in {'application/vnd.ms-excel.threadedcomments+xml',
                                        'application/vnd.ms-excel.person+xml'}:
            p.removed.add(entry.get('PartName', '').lstrip('/'))
            types.remove(entry)
    p.put('[Content_Types].xml', x.dump(types))
    for name, part in p.sheets().items():
        path, rels = x.sheet_relationships(p, part)
        restoring = states[name].get('threaded') is not None
        for rel in list(rels):
            if _kind(rel) in {'threadedComment', 'threadedComments'} or (
                    restoring and _kind(rel) in {'comments', 'vmlDrawing'}):
                target = resolve(part, rel.get('Target', ''))
                p.removed.add(target)
                rels.remove(rel)
        if p.has(path):
            p.put(path, x.dump(rels))
        if restoring:
            p.put(part, x.set_element(p.read(part), 'legacyDrawing', None))
    path, rels = x.sheet_relationships(p, 'xl/workbook.xml')
    for rel in list(rels):
        if _kind(rel) in {'person', 'persons'}:
            p.removed.add(resolve('xl/workbook.xml', rel.get('Target', '')))
            rels.remove(rel)
    p.put(path, x.dump(rels))
    if bundles:
        persons = bundles[0]['persons']
        if any(b['persons'] != persons for b in bundles[1:]):
            raise ValueError('persons giữa các sheet không nhất quán')
        for entry in persons:
            path, _ = x.next_part(p, 'xl/persons/toolkitPerson', '.xml')
            _attach(p, 'xl/workbook.xml', entry, path)
    for name, state in states.items():
        if state.get('threaded') is None:
            continue
        part = p.sheet(name)
        for entry in state['threaded']['parts']:
            kind = _kind(entry['attrs'])
            prefix, suffix = ('xl/drawings/toolkitVml', '.vml') if kind == 'vmlDrawing' else (
                ('xl/comments/toolkitComment', '.xml') if kind == 'comments' else
                ('xl/threadedComments/toolkitThread', '.xml'))
            path, _ = x.next_part(p, prefix, suffix)
            rid = _attach(p, part, entry, path)
            if kind == 'vmlDrawing':
                p.put(part, x.set_element(p.read(part), 'legacyDrawing',
                    x.node('legacyDrawing', {'{' + x.REL + '}id': rid})))
    types = x.xml(p.read('[Content_Types].xml'))
    for entry in list(types):
        if entry.get('PartName', '').lstrip('/') in p.removed:
            types.remove(entry)
    p.put('[Content_Types].xml', x.dump(types))
    validate_package(p)
