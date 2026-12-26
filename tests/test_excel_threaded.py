"""Kiểm hội thoại và lỗi ô bằng dữ liệu tổng hợp, engine giả, không cần UNO."""
import os
import copy
import json
from pathlib import Path
import shutil
import subprocess
import sys
import unittest
from unittest.mock import patch
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import excel as x
from editing import excel_threaded as t
from editing.package import require_safe
import test_excel_structure_metadata as fixtures


def damage_bundle(p):
    for part in p.sheets().values():
        path, rels = x.sheet_relationships(p, part)
        for rel in list(rels):
            if t._kind(rel) in {'threadedComment', 'threadedComments', 'comments', 'vmlDrawing'}:
                p.removed.add(t.resolve(part, rel.get('Target')))
                rels.remove(rel)
        p.put(path, x.dump(rels))
        p.put(part, x.set_element(p.read(part), 'legacyDrawing', None))


def bundle_at(path, sheet):
    p = x.Package(path)
    try:
        t.validate_package(p)
        return t.capture(p, p.sheet(sheet))
    finally:
        p.close()


class ThreadedTests(unittest.TestCase):
    setUpClass = classmethod(fixtures.StructureMetadataTests.setUpClass.__func__)
    tearDownClass = classmethod(fixtures.StructureMetadataTests.tearDownClass.__func__)
    source = fixtures.StructureMetadataTests.source
    roundtrip = fixtures.StructureMetadataTests.roundtrip

    def threaded_source(self):
        source = self.source([dict(op='comment', cell='B2', text='Nội dung tổng hợp', author='tc={root}')])
        p = x.Package(source)
        part = p.sheet(self.sheet)
        root = x.E.Element(t.TQ + 'ThreadedComments', nsmap={None: t.TC})
        for ident, parent in (('{root}', None), ('{reply}', '{root}'), ('{reply2}', '{reply}')):
            c = x.E.SubElement(root, t.TQ + 'threadedComment', id=ident, ref='B2', personId='{person}')
            if parent:
                c.set('parentId', parent)
            x.E.SubElement(c, t.TQ + 'text').text = 'Nội dung tổng hợp'
        path = 'xl/threadedComments/threadedComment1.xml'
        p.put(path, x.dump(root))
        x.add_rel(p, part, '../threadedComments/threadedComment1.xml', '../2017/10/relationships/threadedComment')
        x.content_type(p, path, 'application/vnd.ms-excel.threadedcomments+xml')
        persons = x.E.Element(t.TQ + 'personList', nsmap={None: t.TC})
        x.E.SubElement(persons, t.TQ + 'person', id='{person}', displayName='Tổng hợp')
        path = 'xl/persons/person.xml'
        p.put(path, x.dump(persons))
        x.add_rel(p, 'xl/workbook.xml', 'persons/person.xml', '../2017/10/relationships/person')
        x.content_type(p, path, 'application/vnd.ms-excel.person+xml')
        p.save(self.root / 'threaded.xlsx')
        p.close()
        return self.root / 'threaded.xlsx'

    def test_local_preserves_bytes_and_refuses_thread_changes(self):
        source = self.threaded_source()
        self.assertTrue(require_safe(source)['safe_to_edit'])
        p = x.Package(source)
        saved = {n: p.read(n) for n in p.z.namelist() if any(
            token in n.lower() for token in ('comment', 'person', '.vml', '.rels'))}
        for op in (dict(op='set_cells', cells={'Z9': 'Tổng hợp'}),
                   dict(op='style', range='Z9', style={'font': {'bold': True}}),
                   dict(op='merge', range='Z20:AA20'), dict(op='column_width', columns='Z', width=20)):
            x.local_operation(p, dict(sheet=self.sheet, **op))
        for n, raw in saved.items():
            self.assertEqual(p.read(n), raw)
        for kind in ('comment', 'remove_comment'):
            with self.assertRaisesRegex(ValueError, 'comment hội thoại'):
                x.local_operation(p, dict(op=kind, sheet=self.sheet, cell='B2', text='Tổng hợp'))
        p.close()

    def test_real_local_roundtrip_byte_identity(self):
        sources = sorted(Path(os.environ.get('OFFICE_TEST_SAMPLES') or 'tests/samples').glob('threaded[0-7].xlsx'))
        if len(sources) != 8:
            self.skipTest('Không có đủ tám bản chép thật')
        def engine(command, **kwargs):
            req = json.loads(Path(command[-1]).read_text())
            shutil.copyfile(req['source'], req['output'])
            return subprocess.CompletedProcess(command, 0, '{"calculate_all":true}', '')
        for index, source in enumerate(sources):
            with self.subTest(fixture=index):
                require_safe(source)
                p = x.Package(source)
                sheet = next(iter(p.sheets()))
                saved = {n: p.read(n) for n in p.z.namelist() if any(
                    tok in n.lower() for tok in ('comment', 'person', '.vml', '.rels'))}
                p.close()
                output = self.root / f'real-{index}.xlsx'
                try:
                    spec = {'operations': [dict(op='set_cells', sheet=sheet, cells={'ZZ9999': 'Tổng hợp'})]}
                    with patch.object(x, '_runtime', return_value=('unused', 'unused')), \
                         patch.object(x.subprocess, 'run', side_effect=engine):
                        x.edit(source, output, spec)
                    x.verify(source, output, spec)
                except Exception:
                    raise AssertionError('Roundtrip mẫu thật thất bại; đã ẩn dữ liệu') from None
                p = x.Package(output)
                for n, raw in saved.items():
                    self.assertTrue(p.read(n) == raw, 'Part phải giống byte')
                p.close()

    def test_structure_axes_chain_and_engine_loss(self):
        source = self.threaded_source()
        for op, expected in ((dict(op='insert_rows', index=1), 'B3'),
                             (dict(op='insert_columns', index=1), 'C2'),
                             (dict(op='delete_rows', index=1), 'B1'),
                             (dict(op='delete_columns', index=1), 'A2'),
                             (dict(op='move_rows', start=2, count=1, destination=8), 'B8'),
                             (dict(op='move_columns', start=2, count=1, destination=8), 'H2'),
                             (dict(op='delete_rows', index=2), None)):
            with self.subTest(operation=op['op']):
                output = self.roundtrip(source, [dict(sheet=self.sheet, **op)], damage_bundle)
                bundle = bundle_at(output, self.sheet)
                threads = [x.xml(e['raw']) for e in bundle['parts']
                           if t._kind(e['attrs']) in {'threadedComment', 'threadedComments'}]
                cs = [c for root in threads for c in root]
                self.assertEqual(len(cs), 3 if expected else 0)
                self.assertEqual({c.get('ref') for c in cs}, {expected} if expected else set())
                if expected:
                    self.assertEqual(cs[2].get('parentId'), cs[1].get('id'))
                    self.assertEqual(cs[1].get('parentId'), cs[0].get('id'))
                    note = next(x.xml(e['raw']) for e in bundle['parts'] if t._kind(e['attrs']) == 'comments')
                    self.assertEqual(note.findtext(f'{x.Q}authors/{x.Q}author'), 'tc=' + cs[0].get('id'))
                    vml = next(x.xml(e['raw']) for e in bundle['parts'] if t._kind(e['attrs']) == 'vmlDrawing')
                    cd = next(vml.iter('{urn:schemas-microsoft-com:office:excel}ClientData'))
                    self.assertEqual(int(cd.findtext('{urn:schemas-microsoft-com:office:excel}Row')) + 1,
                                     x.coord(expected)[1])

    def test_copy_rename_delete_ids_and_relationships(self):
        source = self.threaded_source()
        p = x.Package(source)
        try:
            operations = [dict(op='copy_sheet', sheet=self.sheet, name='Copy'),
                          dict(op='rename_sheet', sheet=self.sheet, name='Renamed'),
                          dict(op='insert_rows', sheet='Copy', index=1),
                          dict(op='delete_sheet', sheet=self.other)]
            states = x.structural_metadata(p, operations)
            original = t.validate_bundle(states['Renamed']['threaded'])
            cloned = t.validate_bundle(states['Copy']['threaded'])
            self.assertFalse(original & cloned)
            # Engine giả tạo danh sách sheet đích và làm mất toàn bộ comment.
            raw = p.read(p.sheet(self.sheet))
            root = x.xml(p.read('xl/workbook.xml'))
            sheets = root.find(x.Q + 'sheets')
            sheets[:] = []
            for index, name in enumerate(states, 10):
                part = f'xl/worksheets/fake{index}.xml'
                p.put(part, raw)
                rid = x.add_rel(p, 'xl/workbook.xml', f'worksheets/fake{index}.xml', 'worksheet')
                x.E.SubElement(sheets, x.Q + 'sheet', name=name, sheetId=str(index),
                               attrib={'{' + x.REL + '}id': rid})
            p.put('xl/workbook.xml', x.dump(root))
            damage_bundle(p)
            x.restore_structural_metadata(p, states)
            out = self.root / 'copy-repaired.xlsx'
            p.save(out)
        finally:
            p.close()
        self.assertEqual(t.validate_bundle(bundle_at(out, 'Renamed')), original)
        self.assertEqual(t.validate_bundle(bundle_at(out, 'Copy')), cloned)
        p = x.Package(out)
        self.assertNotIn(self.other, p.sheets())
        for name in ('Renamed', 'Copy'):
            part = p.sheet(name)
            self.assertEqual(len(t.thread_parts(p, part)), 1)
            self.assertEqual(len(x.related_parts(p, part, 'comments')), 1)
            self.assertEqual(len(x.related_parts(p, part, 'vmlDrawing')), 1)
        p.close()

    def test_invalid_chain_person_note_refused(self):
        source = self.threaded_source()
        b = bundle_at(source, self.sheet)
        for failure in ('orphan', 'cycle', 'person', 'note'):
            damaged = copy.deepcopy(b)
            thread = next(e for e in damaged['parts'] if t._kind(e['attrs']) == 'threadedComment')
            root = x.xml(thread['raw'])
            if failure == 'orphan': root[1].set('parentId', '{missing}')
            if failure == 'cycle': root[0].set('parentId', root[2].get('id'))
            if failure == 'person': root[0].set('personId', '{missing}')
            thread['raw'] = x.dump(root)
            if failure == 'note':
                note = next(e for e in damaged['parts'] if t._kind(e['attrs']) == 'comments')
                root = x.xml(note['raw'])
                root.find(f'{x.Q}authors/{x.Q}author').text = 'tc={missing}'
                note['raw'] = x.dump(root)
            with self.subTest(failure=failure), self.assertRaises(ValueError):
                t.validate_bundle(damaged)


    def test_dependencies_and_broken_vml_refused_before_engine(self):
        source = self.threaded_source()
        p = x.Package(source)
        part = p.sheet(self.sheet)
        thread = t.thread_parts(p, part)[0]
        x.add_rel(p, thread, '../metadata.xml', 'workbookmetadata')
        p.put('xl/metadata.xml', b'<metadata/>')
        path = self.root / 'dependency.xlsx'
        p.save(path)
        p.close()
        # Sửa cục bộ giữ nguyên dependency, đổi cấu trúc từ chối trước engine.
        require_safe(path)
        with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
            with self.assertRaisesRegex(ValueError, 'relationship phụ'):
                x.run_uno(path, self.root / 'refused.xlsx', [dict(op='insert_rows', sheet=self.sheet, index=1)])
        p = x.Package(source)
        p.put(part, x.set_element(p.read(part), 'legacyDrawing', None))
        with self.assertRaisesRegex(ValueError, 'legacyDrawing'):
            x.structural_metadata(p, [dict(op='insert_rows', sheet=self.sheet, index=1)])
        p.close()

    def google_source(self, source):
        p = x.Package(source)
        part = p.sheet(self.sheet)
        comment = x.related_parts(p, part, 'comments')[0]
        relpath, rels = x.sheet_relationships(p, comment)
        x.E.SubElement(rels, '{' + x.PKG + '}Relationship', Id='google',
            Type='http://customschemas.google.com/relationships/workbookmetadata',
            Target='../metadata/comment.bin')
        p.put(relpath, x.dump(rels))
        p.put('xl/metadata/comment.bin', b'invented-comment-id: invented-text')
        source = self.root / 'google.xlsx'
        p.save(source)
        p.close()
        return source, relpath, x.dump(rels)

    def test_google_comment_bundle_refuses_structure_and_preserves_local_edits(self):
        source, relpath, rels_raw = self.google_source(self.threaded_source())
        for op in [dict(op='insert_rows', sheet=self.sheet, index=1),
                   dict(op='insert_columns', sheet=self.sheet, index=1),
                   dict(op='rename_sheet', sheet=self.sheet, name='New')]:
            with patch.object(x, '_runtime', side_effect=AssertionError('Không chạy engine')):
                with self.assertRaisesRegex(ValueError, 'Google Sheets.*vẫn sửa được ô.*hàng, cột và sheet'):
                    x.run_uno(source, self.root / 'no.xlsx', [op])
        # Nhánh cục bộ có tính lại cũng phải giữ byte của dependency.
        p = x.Package(source)
        x.local_operation(p, dict(op='set_cells', sheet=self.sheet, cells={'Z1': 5}))
        local = self.root / 'google-local.xlsx'
        p.save(local)
        p.close()
        calculated = self.roundtrip(local, [])
        output = self.root / 'google-cache.xlsx'
        x.transplant_caches(local, calculated, output)
        p = x.Package(output)
        self.assertEqual(p.read('xl/metadata/comment.bin'), b'invented-comment-id: invented-text')
        self.assertEqual(p.read(relpath), rels_raw)
        p.close()

    def test_google_legacy_notes_only_accept_structure_and_keep_text(self):
        source, _, _ = self.google_source(self.source([
            dict(op='comment', cell='B2', text='Ghi chú giả', author='Test')]))
        for operation, sheet, address in [
                (dict(op='insert_rows', index=1), self.sheet, 'B3'),
                (dict(op='insert_columns', index=1), self.sheet, 'C2'),
                (dict(op='rename_sheet', name='New'), 'New', 'B2')]:
            with self.subTest(operation=operation):
                def engine(p):
                    for part in x.related_parts(p, p.sheet(self.sheet), 'comments'):
                        comments = x.xml(p.read(part))
                        for comment in comments.findall(f'{x.Q}commentList/{x.Q}comment'):
                            comment.set('ref', address)
                        p.put(part, x.dump(comments))
                    if operation['op'] == 'rename_sheet':
                        wb = x.xml(p.read('xl/workbook.xml'))
                        wb.find(x.Q + 'sheets')[0].set('name', 'New')
                        p.put('xl/workbook.xml', x.dump(wb))
                output = self.roundtrip(source, [dict(sheet=self.sheet, **operation)], engine)
                p = x.Package(output)
                try:
                    self.assertIsNone(t.capture(p, p.sheet(sheet)))
                    notes = x.comment_metadata(p, p.sheet(sheet))
                    self.assertEqual(set(notes), {address})
                    self.assertEqual(notes[address], ('Ghichúgiả', 'Test'))
                finally:
                    p.close()

    def test_delete_threaded_sheet_removes_relations_and_content_types(self):
        source = self.threaded_source()
        p = x.Package(source)
        try:
            states = x.structural_metadata(p, [dict(op='delete_sheet', sheet=self.sheet)])
            root = x.xml(p.read('xl/workbook.xml'))
            sheets = root.find(x.Q + 'sheets')
            for sheet in list(sheets):
                if sheet.get('name') == self.sheet:
                    sheets.remove(sheet)
            p.put('xl/workbook.xml', x.dump(root))
            x.restore_structural_metadata(p, states)
            self.assertFalse(any(t.thread_parts(p, part) for part in p.sheets().values()))
            types = x.xml(p.read('[Content_Types].xml'))
            self.assertFalse(any('threadedcomments' in e.get('ContentType', '') or
                                 e.get('ContentType', '').endswith('.person+xml') for e in types))
            self.assertFalse(any(e.get('PartName', '').lstrip('/') in p.removed for e in types))
        finally:
            p.close()

    def test_restored_relationship_types_are_exact(self):
        source = self.threaded_source()
        original = bundle_at(source, self.sheet)
        # Dùng URI thực, không chỉ kiểm tra đuôi relationship.
        for e in original['parts']:
            if t._kind(e['attrs']) == 'threadedComment':
                e['attrs']['Type'] = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment'
        for e in original['persons']:
            e['attrs']['Type'] = 'http://schemas.microsoft.com/office/2017/10/relationships/person'
        p = x.Package(source)
        states = x.structural_metadata(p, [])
        states[self.sheet]['threaded'] = original
        damage_bundle(p)
        x.restore_structural_metadata(p, states)
        restored = t.capture(p, p.sheet(self.sheet))
        self.assertEqual([e['attrs']['Type'] for e in original['parts']],
                         [e['attrs']['Type'] for e in restored['parts']])
        self.assertEqual([e['attrs']['Type'] for e in original['persons']],
                         [e['attrs']['Type'] for e in restored['persons']])
        types = x.xml(p.read('[Content_Types].xml'))
        self.assertFalse(any(e.get('PartName', '').lstrip('/') in p.removed for e in types))
        p.close()


if __name__ == "__main__":
    unittest.main()
