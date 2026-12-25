"""Đọc Word/PowerPoint với chỉ số dùng lại được cho editor và XML phức tạp."""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from docx import Document
from pptx import Presentation
from pptx.util import Inches
from editing.doc_read import read_docx, read_pptx, W
from editing import word, slides


class DocReadTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.doc = self.root / 'a.docx'
        self.deck = self.root / 'a.pptx'

    def xml_doc(self, body, **parts):
        with zipfile.ZipFile(self.doc, 'w') as z:
            z.writestr('word/document.xml', f'<w:document xmlns:w="{W[1:-1]}"><w:body>{body}</w:body></w:document>')
            for name, text in parts.items():
                z.writestr(name, text)

    def test_docx_indices_drive_edit_with_empty_blocks_and_control(self):
        d = Document()
        d.add_paragraph('')
        d.add_table(rows=1, cols=1).cell(0, 0).text = 'Ô'
        d.add_paragraph('Đích')
        # Content control không được editor đánh số.
        from docx.oxml import parse_xml
        d._element.body.insert(0, parse_xml(f'<w:sdt xmlns:w="{W[1:-1]}"><w:sdtContent><w:p><w:r><w:t>Điều khiển</w:t></w:r></w:p></w:sdtContent></w:sdt>'))
        d.save(self.doc)
        data = read_docx(self.doc)
        self.assertEqual(data['total_blocks'], 3)
        self.assertTrue(data['blocks'][0]['content_control'])
        entry = next(b for b in data['blocks'] if b.get('text') == 'Đích')
        self.assertEqual((entry['block'], entry['paragraph']), (3, 2))
        out = self.root / 'edit.docx'
        word.edit(self.doc, out, {'schema_version': 1, 'operations': [{'op': 'set_text', 'target': {'paragraph': entry['paragraph']}, 'text': 'Đã sửa'}]})
        self.assertEqual(read_docx(out)['blocks'][-1]['text'], 'Đã sửa')
        word.edit(self.doc, out, {'schema_version': 1, 'operations': [{'op': 'delete_block', 'block': entry['block']}]})
        self.assertFalse(any(b.get('text') == 'Đích' for b in read_docx(out)['blocks']))
        table = next(b for b in data['blocks'] if 'table' in b)
        word.edit(self.doc, out, {'schema_version': 1, 'operations': [{'op': 'set_cell', 'table': table['table'], 'row': 1, 'col': 1, 'text': 'Mới'}]})
        self.assertEqual(read_docx(out)['blocks'][1]['rows'], [['Mới']])

    def test_current_text_changes_and_comment_anchor(self):
        self.xml_doc('''<w:p><w:r><w:t>Đầu </w:t></w:r><w:commentRangeStart w:id="0"/>
<w:ins w:author="A"><w:r><w:t>thêm</w:t></w:r></w:ins><w:commentRangeEnd w:id="0"/>
<w:del><w:r><w:delText>xóa</w:delText></w:r></w:del><w:moveFrom><w:r><w:t>chuyển cũ</w:t></w:r></w:moveFrom>
<w:moveTo><w:r><w:t> mới</w:t></w:r></w:moveTo></w:p>''', **{'word/comments.xml': f'<w:comments xmlns:w="{W[1:-1]}"><w:comment w:id="0" w:author="B"><w:p><w:r><w:t>Ghi chú</w:t></w:r></w:p></w:comment></w:comments>'})
        data = read_docx(self.doc)
        self.assertEqual(data['blocks'][0]['text'], 'Đầu thêm mới')
        self.assertEqual([c['type'] for c in data['blocks'][0]['changes']], ['insert', 'delete', 'delete', 'insert'])
        self.assertEqual(data['comments'][0]['on'], 'thêm')

    def test_page_breaks_follow_python_docx_text(self):
        from docx.enum.text import WD_BREAK
        d = Document()
        p = d.add_paragraph('A')
        p.add_run().add_break(WD_BREAK.PAGE)
        p.add_run('B').add_break(WD_BREAK.COLUMN)
        p.add_run('C').add_break()
        p.add_run('D')
        d.save(self.doc)
        self.assertEqual(read_docx(self.doc)['blocks'][0]['text'], Document(self.doc).paragraphs[0].text)

    def test_cell_preserves_leading_and_trailing_newlines(self):
        d = Document()
        d.add_table(rows=1, cols=1).cell(0, 0).text = '\nNội dung\n'
        d.save(self.doc)
        self.assertEqual(read_docx(self.doc)['blocks'][0]['rows'], [['\nNội dung\n']])

    def test_tables_merge_nested_and_find_row_numbers(self):
        self.xml_doc('''<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/></w:tcPr>
<w:p><w:r><w:t>Ngoài</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Lồng</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc></w:tr>
<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t>Tìm</w:t></w:r></w:p></w:tc></w:tr></w:tbl>''')
        rows = read_docx(self.doc)['blocks'][0]['rows']
        self.assertEqual(rows[0][0], {'text': 'Ngoài\nLồng', 'columns': 2})
        self.assertEqual(rows[1][0], {'text': '', 'merged_above': True})
        hit = read_docx(self.doc, {'find': 'TÌM'})['blocks'][0]
        self.assertEqual((hit['row_numbers'], hit['total_rows'], hit['rows']), ([2], 2, [rows[1]]))

    def test_boxes_fallback_control_hyperlink_and_parts(self):
        self.xml_doc('''<w:p xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:sdt><w:sdtContent><w:r><w:t>Trong</w:t></w:r></w:sdtContent></w:sdt><w:hyperlink r:id="r1"><w:r><w:t>Link</w:t></w:r></w:hyperlink>
<mc:AlternateContent><mc:Choice Requires="w"><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Hộp</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></mc:Choice>
<mc:Fallback><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>Hộp</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></mc:Fallback></mc:AlternateContent></w:p>''', **{
            'word/_rels/document.xml.rels': '<Relationships><Relationship Id="r1" Target="https://example.org"/></Relationships>',
            'word/header1.xml': f'<w:hdr xmlns:w="{W[1:-1]}"><w:p><w:r><w:t>Đầu</w:t></w:r></w:p></w:hdr>',
            'word/footer1.xml': f'<w:ftr xmlns:w="{W[1:-1]}"><w:p><w:r><w:t>Chân</w:t></w:r></w:p></w:ftr>',
            'word/footnotes.xml': f'<w:footnotes xmlns:w="{W[1:-1]}"><w:footnote w:id="-1" w:type="separator"/><w:footnote w:id="1"><w:p><w:r><w:t>Chú thích</w:t></w:r></w:p></w:footnote></w:footnotes>'})
        data = read_docx(self.doc, {'styles': True})
        b = data['blocks'][0]
        self.assertEqual((b['text'], b['text_boxes']), ('TrongLink', ['Hộp']))
        self.assertEqual(b['runs'][-1]['link'], 'https://example.org')
        self.assertEqual([data[k][0]['text'] for k in ('headers', 'footers', 'footnotes')], ['Đầu', 'Chân', 'Chú thích'])

    def test_table_cell_boxes_drawings_and_part_boxes_deletions(self):
        wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
        mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
        self.xml_doc(
            f'''<w:tbl xmlns:wp="{wp}"><w:tr><w:tc><w:p><w:r><w:t>Ô</w:t></w:r>
<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Img" descr="Ảnh ô"/></wp:inline>
<w:txbxContent><w:p><w:r><w:t>Hộp ngoài</w:t></w:r><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Hộp trong</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p></w:tc></w:tr></w:tbl>''',
            **{
                'word/header1.xml': f'<w:hdr xmlns:w="{W[1:-1]}" xmlns:mc="{mc}"><w:p><mc:AlternateContent><mc:Choice Requires="w"><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Mã TL</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></mc:Choice><mc:Fallback><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>Mã TL</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></mc:Fallback></mc:AlternateContent></w:p></w:hdr>',
                'word/footer1.xml': f'<w:ftr xmlns:w="{W[1:-1]}"><w:p><w:del w:author="A"><w:r><w:delText>Chân cũ</w:delText></w:r></w:del></w:p></w:ftr>',
                'word/footnotes.xml': f'<w:footnotes xmlns:w="{W[1:-1]}"><w:footnote w:id="1"><w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Hộp chú thích</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r><w:del w:author="A"><w:r><w:delText>Đã xóa</w:delText></w:r></w:del></w:p></w:footnote></w:footnotes>',
                'word/comments.xml': f'<w:comments xmlns:w="{W[1:-1]}"><w:comment w:id="0" w:author="B"><w:p><w:r><w:t>Giữ</w:t></w:r><w:del w:author="B"><w:r><w:delText>Bỏ</w:delText></w:r></w:del></w:p></w:comment></w:comments>',
            },
        )
        data = read_docx(self.doc)
        cell = data['blocks'][0]['rows'][0][0]
        self.assertEqual(cell['text'], 'Ô')
        self.assertEqual(cell['text_boxes'], ['Hộp ngoài\nHộp trong'])
        self.assertEqual(cell['drawings'], ['Ảnh ô'])
        self.assertEqual(data['headers'], [{'part': 'header1.xml', 'text': 'Mã TL'}])
        self.assertEqual(data['footers'][0]['changes'][0]['text'], 'Chân cũ')
        self.assertEqual(data['footnotes'][0]['text'], 'Hộp chú thích')
        self.assertEqual(data['footnotes'][0]['changes'][0]['text'], 'Đã xóa')
        self.assertEqual(data['comments'][0]['changes'][0]['text'], 'Bỏ')
        self.assertEqual(read_docx(self.doc, {'find': 'hộp trong'})['matched_blocks'], 1)

    def test_content_control_after_block_and_range_partition(self):
        self.xml_doc('''
<w:sdt><w:sdtContent><w:p><w:r><w:t>Bìa</w:t></w:r></w:p></w:sdtContent></w:sdt>
<w:p><w:r><w:t>Đ1</w:t></w:r></w:p>
<w:sdt><w:sdtContent><w:p><w:r><w:t>Sau1</w:t></w:r></w:p></w:sdtContent></w:sdt>
<w:p><w:r><w:t>Đ2</w:t></w:r></w:p>
<w:sdt><w:sdtContent><w:p><w:r><w:t>Sau2</w:t></w:r></w:p></w:sdtContent></w:sdt>
<w:p><w:r><w:t>Đ3</w:t></w:r></w:p>
<w:sdt><w:sdtContent><w:p><w:r><w:t>Cuối</w:t></w:r></w:p></w:sdtContent></w:sdt>''')
        full = read_docx(self.doc)['blocks']
        controls = [(b['text'], b['after_block']) for b in full if b.get('content_control')]
        self.assertEqual(controls, [('Bìa', 0), ('Sau1', 1), ('Sau2', 2), ('Cuối', 3)])
        part1 = [b['text'] for b in read_docx(self.doc, {'range': '1:2'})['blocks']]
        part2 = [b['text'] for b in read_docx(self.doc, {'range': '3:3'})['blocks']]
        self.assertEqual(part1, ['Bìa', 'Đ1', 'Sau1', 'Đ2', 'Sau2'])
        self.assertEqual(part2, ['Đ3', 'Cuối'])
        self.assertEqual(part1 + part2, [b['text'] for b in full])

    def test_deleted_boxes_table_del_find_and_comment_anchors(self):
        wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
        mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
        self.xml_doc(
            f'''<w:p xmlns:wp="{wp}" xmlns:mc="{mc}">
<w:r><w:t>Sống</w:t></w:r>
<w:del w:author="U"><w:r><w:drawing><wp:inline><wp:docPr id="1" name="OldPic"/></wp:inline>
<w:txbxContent><w:p><w:r><w:t>Hộp đã xóa</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:del>
<w:commentRangeStart w:id="1"/><mc:AlternateContent><mc:Choice Requires="w"><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Hộp giữ</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></mc:Choice><mc:Fallback><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>Hộp giữ</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></mc:Fallback></mc:AlternateContent><w:commentRangeEnd w:id="1"/>
<w:commentRangeStart w:id="2"/><w:del w:author="U"><w:r><w:delText>Chữ xóa</w:delText></w:r></w:del><w:commentRangeEnd w:id="2"/>
</w:p>
<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Hàng 1</w:t></w:r></w:p></w:tc></w:tr>
<w:tr><w:tc><w:p><w:r><w:t>Giá mới</w:t></w:r><w:del w:author="U"><w:r><w:delText>Giá cũ</w:delText></w:r></w:del></w:p></w:tc></w:tr></w:tbl>''',
            **{'word/comments.xml': f'<w:comments xmlns:w="{W[1:-1]}"><w:comment w:id="1" w:author="A"><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:comment><w:comment w:id="2" w:author="A"><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:comment></w:comments>'},
        )
        data = read_docx(self.doc)
        p = data['blocks'][0]
        self.assertEqual(p['text_boxes'], ['Hộp giữ'])
        self.assertNotIn('drawings', p)
        by_id = {c['id']: c['on'] for c in data['comments']}
        self.assertEqual(by_id, {'1': 'Hộp giữ', '2': 'Chữ xóa'})
        hit = read_docx(self.doc, {'find': 'giá cũ'})
        self.assertEqual(hit['matched_blocks'], 1)
        self.assertEqual(hit['blocks'][0]['row_numbers'], [2])
        self.assertEqual(hit['blocks'][0]['rows'], [['Giá mới']])

    def make_deck(self):
        p = Presentation()
        s = p.slides.add_slide(p.slide_layouts[6])
        s.shapes.add_textbox(0, 0, Inches(2), Inches(1))
        s.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text = 'Đích'
        s.notes_slide.notes_text_frame.text = 'Ghi chú'
        p.slides.add_slide(p.slide_layouts[6])
        p.save(self.deck)

    def test_pptx_shape_index_drives_edit_and_find(self):
        self.make_deck()
        data = read_pptx(self.deck, {'find': 'đích', 'styles': True})
        entry = data['slides'][0]['shapes'][0]
        self.assertEqual(entry['shape'], 2)
        out = self.root / 'edit.pptx'
        slides.edit(self.deck, out, {'schema_version': 1, 'operations': [{'op': 'set_text', 'slide': 1, 'shape': entry['shape'], 'text': 'Mới'}]})
        self.assertEqual(read_pptx(out)['slides'][0]['shapes'][1]['paragraphs'], ['Mới'])
        self.assertEqual(read_pptx(self.deck, {'find': 'ghi chú'})['matched_slides'], 1)

    def _inject_pptx_parts(self, src, dst, smartart_items, legacy_comment, modern_comment):
        p_ns = 'http://schemas.openxmlformats.org/presentationml/2006/main'
        a_ns = 'http://schemas.openxmlformats.org/drawingml/2006/main'
        dgm_ns = 'http://schemas.openxmlformats.org/drawingml/2006/diagram'
        r_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        p188_ns = 'http://schemas.microsoft.com/office/powerpoint/2018/8/main'
        with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, 'w') as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == 'ppt/slides/slide1.xml':
                    gf = (f'<p:graphicFrame xmlns:p="{p_ns}" xmlns:a="{a_ns}" xmlns:dgm="{dgm_ns}" xmlns:r="{r_ns}">'
                          f'<p:nvGraphicFramePr><p:cNvPr id="99" name="Diagram 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                          f'<p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm>'
                          f'<a:graphic><a:graphicData uri="{dgm_ns}"><dgm:relIds r:dm="rId90"/></a:graphicData></a:graphic>'
                          f'</p:graphicFrame>')
                    raw = raw.replace(b'</p:spTree>', gf.encode() + b'</p:spTree>')
                elif item.filename == 'ppt/slides/_rels/slide1.xml.rels':
                    extra = (
                        '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>'
                        '<Relationship Id="rId91" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/>'
                        '<Relationship Id="rId92" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment1.xml"/>'
                    )
                    raw = raw.replace(b'</Relationships>', extra.encode() + b'</Relationships>')
                elif item.filename == 'ppt/_rels/presentation.xml.rels':
                    extra = (
                        '<Relationship Id="rId93" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/>'
                        '<Relationship Id="rId94" Type="http://schemas.microsoft.com/office/2018/10/relationships/authors" Target="authors.xml"/>'
                    )
                    raw = raw.replace(b'</Relationships>', extra.encode() + b'</Relationships>')
                zout.writestr(item, raw)
            pts = ''.join(f'<dgm:pt modelId="{i}"><dgm:t><a:p><a:r><a:t>{t}</a:t></a:r></a:p></dgm:t></dgm:pt>'
                          for i, t in enumerate(smartart_items, 1))
            zout.writestr('ppt/diagrams/data1.xml', f'<dgm:dataModel xmlns:dgm="{dgm_ns}" xmlns:a="{a_ns}"><dgm:ptLst>{pts}</dgm:ptLst></dgm:dataModel>')
            zout.writestr('ppt/commentAuthors.xml', f'<p:cmAuthorLst xmlns:p="{p_ns}"><p:cmAuthor id="0" name="An"/></p:cmAuthorLst>')
            zout.writestr('ppt/comments/comment1.xml', f'<p:cmLst xmlns:p="{p_ns}"><p:cm authorId="0" dt="2026-01-01" idx="1"><p:text>{legacy_comment}</p:text></p:cm></p:cmLst>')
            zout.writestr('ppt/authors.xml', f'<p188:authorLst xmlns:p188="{p188_ns}"><p188:author id="{{u1}}" name="Bình"/></p188:authorLst>')
            zout.writestr('ppt/comments/modernComment1.xml', f'<p188:cmLst xmlns:p188="{p188_ns}" xmlns:a="{a_ns}"><p188:cm id="{{c1}}" authorId="{{u1}}" created="2026-01-02" status="active"><p188:txBody><a:p><a:r><a:t>{modern_comment}</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>')

    def test_pptx_reads_smartart_and_legacy_modern_comments(self):
        self.make_deck()
        rich = self.root / 'rich.pptx'
        self._inject_pptx_parts(self.deck, rich, ['Bước 1', 'Bước 2'], 'Góp ý cũ', 'Góp ý mới')
        data = read_pptx(rich)
        slide = data['slides'][0]
        diagram = next(s for s in slide['shapes'] if s['name'] == 'Diagram 1')
        self.assertEqual(diagram['smartart'], ['Bước 1', 'Bước 2'])
        self.assertEqual(slide['comments'], [
            {'author': 'An', 'date': '2026-01-01', 'text': 'Góp ý cũ'},
            {'author': 'Bình', 'date': '2026-01-02', 'text': 'Góp ý mới', 'status': 'active'},
        ])
        self.assertEqual(read_pptx(rich, {'find': 'bước 2'})['matched_slides'], 1)
        self.assertEqual(read_pptx(rich, {'find': 'góp ý mới'})['matched_slides'], 1)

    def test_ranges_limits_and_invalid_options(self):
        d = Document()
        for t in ('Một', 'Hai', 'Ba'):
            d.add_paragraph(t)
        d.save(self.doc)
        self.make_deck()
        self.assertEqual(read_docx(self.doc, {'range': '2:3', 'limit': 1})['blocks'][0]['block'], 2)
        self.assertTrue(read_docx(self.doc, {'limit': 1})['truncated'])
        self.assertEqual(read_pptx(self.deck, {'range': '2'})['slides'][0]['slide'], 2)
        for reader, source in ((read_docx, self.doc), (read_pptx, self.deck)):
            for options in ({'range': '1:'}, {'range': '0'}, {'range': '3:2'}, {'range': '1:2:3'}, {'range': 'x'}, {'limit': 0}, {'limit': True}, {'limit': 1.5}, {'layout': True}, {'sheets': ['x']}):
                with self.subTest(reader=reader.__name__, options=options), self.assertRaises(ValueError):
                    reader(source, options)
