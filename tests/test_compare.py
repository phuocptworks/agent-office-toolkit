"""So sánh nội dung ba định dạng, có giới hạn và phân biệt giá trị tính lại."""
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from docx import Document
from pptx import Presentation
from editing.compare import compare


class CompareTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def write_doc(self, path, texts):
        d = Document()
        for text in texts:
            d.add_paragraph(text)
        d.save(path)

    def write_book(self, path, sheets, cells=''):
        ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        with zipfile.ZipFile(path, 'w') as z:
            z.writestr('xl/workbook.xml', f'<workbook xmlns="{ns}" xmlns:r="{rel}"><sheets>' + ''.join(f'<sheet name="{name}" sheetId="{i}" r:id="r{i}"/>' for i, name in enumerate(sheets, 1)) + '</sheets></workbook>')
            z.writestr('xl/_rels/workbook.xml.rels', '<Relationships>' + ''.join(f'<Relationship Id="r{i}" Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets)+1)) + '</Relationships>')
            for i in range(1, len(sheets)+1):
                z.writestr(f'xl/worksheets/sheet{i}.xml', f'<worksheet xmlns="{ns}"><sheetData><row r="1">{cells}</row></sheetData></worksheet>')

    def test_identical_all_formats(self):
        for ext in ('docx', 'pptx', 'xlsx'):
            path = self.root / ('a.' + ext)
            if ext == 'docx':
                self.write_doc(path, ['Giống'])
            elif ext == 'pptx':
                p = Presentation()
                p.slides.add_slide(p.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = 'Giống'
                p.save(path)
            else:
                self.write_book(path, ['Một'])
            with self.subTest(ext=ext):
                self.assertEqual(compare(path, path)['identical_content'], True)

    def test_repeated_unchanged_prefix_compare_budget(self):
        import time
        from editing.compare import _diff_units
        old = [('Lặp', 'Lặp', {'block': i}) for i in range(5000)]
        new = [('Lặp', 'Lặp', {'block': i}) for i in range(4999)]
        new.append(('Mới', 'Mới', {'block': 4999}))
        start = time.process_time()
        differences = list(_diff_units(old, new))
        elapsed = time.process_time() - start
        self.assertEqual(len(differences), 1)
        self.assertEqual(differences[0]['type'], 'changed')
        self.assertLess(elapsed, 1.0, 'Đối chiếu prefix giống nhau không được tăng theo bình phương')

    def test_docx_added_removed_changed_and_limit(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        for old, new, kind in ((['A'], ['A', 'B'], 'added'), (['A', 'B'], ['A'], 'removed'), (['A'], ['B'], 'changed')):
            self.write_doc(a, old)
            self.write_doc(b, new)
            self.assertEqual(compare(a, b)['counts'], {kind: 1})
        self.write_doc(a, ['A', 'B'])
        self.write_doc(b, ['C', 'D'])
        result = compare(a, b, {'limit': 1})
        self.assertTrue(result['truncated'])
        self.assertEqual(len(result['differences']), 1)
        self.assertEqual(result['counts'], {'changed': 2})

    def test_sheet_add_remove_rename(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        self.write_book(a, ['Giữ', 'Cũ'])
        self.write_book(b, ['Giữ', 'Mới'])
        self.assertEqual(compare(a, b)['counts'], {'sheet_removed': 1, 'sheet_added': 1})

    def test_pptx_text_add_remove_change(self):
        a, b = self.root/'a.pptx', self.root/'b.pptx'
        def deck(path, texts):
            p = Presentation()
            slide = p.slides.add_slide(p.slide_layouts[6])
            for text in texts:
                slide.shapes.add_textbox(0, 0, 10000, 10000).text = text
            p.save(path)
        for old, new, kind in ((['A'], ['A', 'B'], 'added'), (['A', 'B'], ['A'], 'removed'), (['A'], ['B'], 'changed')):
            deck(a, old)
            deck(b, new)
            self.assertEqual(compare(a, b)['counts'], {kind: 1})

    def test_xlsx_style_only_change_requires_styles(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        for path, bold in ((a, ''), (b, '<b/>')):
            self.write_book(path, ['S'], '<c r="A1"><v>1</v></c>')
            with zipfile.ZipFile(path, 'a') as z:
                z.writestr('xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts><font>' + bold + '</font></fonts><fills/><cellXfs><xf fontId="0"/></cellXfs></styleSheet>')
        self.assertTrue(compare(a, b)['identical_content'])
        self.assertEqual(compare(a, b, {'styles': True})['counts'], {'changed': 1})

    def test_cell_add_remove_change_and_recalculation(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        self.write_book(a, ['S'], '<c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c><c r="C1"><v>7</v></c>')
        self.write_book(b, ['S'], '<c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f><v>4</v></c><c r="D1"><v>8</v></c>')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1, 'recalculated': 1, 'removed': 1, 'added': 1})

    def test_shared_formula_lost_master_changed_and_recalculated(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        base = '<c r="C2"><f t="shared" ref="C2:C3" si="0">A2+B2</f><v>10</v></c><c r="C3"><f t="shared" si="0"/><v>20</v></c>'
        # Mất công thức ở ô follower (ghi đè thành giá trị cứng 20).
        self.write_book(a, ['S'], base)
        self.write_book(b, ['S'], '<c r="C2"><f t="shared" ref="C2:C3" si="0">A2+B2</f><v>10</v></c><c r="C3"><v>20</v></c>')
        res = compare(a, b)
        self.assertFalse(res['identical_content'])
        self.assertEqual(res['counts'], {'changed': 1})
        self.assertEqual(res['differences'][0]['cell'], 'C3')
        # Đổi công thức gốc ở master khi giá trị cache vẫn giữ nguyên.
        self.write_book(b, ['S'], '<c r="C2"><f t="shared" ref="C2:C3" si="0">A2*B2</f><v>10</v></c><c r="C3"><f t="shared" si="0"/><v>20</v></c>')
        res = compare(a, b)
        self.assertEqual(res['counts'], {'changed': 2})
        self.assertEqual({d['cell'] for d in res['differences']}, {'C2', 'C3'})
        # Chỉ đổi giá trị cache ở follower -> báo recalculated.
        self.write_book(b, ['S'], '<c r="C2"><f t="shared" ref="C2:C3" si="0">A2+B2</f><v>10</v></c><c r="C3"><f t="shared" si="0"/><v>25</v></c>')
        res = compare(a, b)
        self.assertEqual(res['counts'], {'recalculated': 1})
        self.assertEqual(res['differences'][0]['cell'], 'C3')

    def test_invalid_limit_and_styles(self):
        a = self.root/'a.docx'
        self.write_doc(a, ['A'])
        for opts in ({'limit': 0}, {'limit': True}, {'limit': -1}, {'styles': True}):
            with self.subTest(opts=opts), self.assertRaises(ValueError):
                compare(a, a, opts)

    def write_xml_doc(self, path, body, **parts):
        w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        with zipfile.ZipFile(path, 'w') as z:
            z.writestr('word/document.xml', f'<w:document xmlns:w="{w}"><w:body>{body}</w:body></w:document>')
            for name, text in parts.items():
                z.writestr(name, text)

    def test_pptx_structured_table_notes_hidden_merge_and_middle_insert(self):
        a, b = self.root/'a.pptx', self.root/'b.pptx'
        # Đổi cột bảng có ô rỗng.
        def tbl_deck(path, row_vals):
            p = Presentation()
            s = p.slides.add_slide(p.slide_layouts[6])
            tbl = s.shapes.add_table(1, 2, 0, 0, 100000, 50000).table
            for i, v in enumerate(row_vals):
                tbl.cell(0, i).text = v
            p.save(path)
        tbl_deck(a, ['', '100 tỷ'])
        tbl_deck(b, ['100 tỷ', ''])
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})

        # Gộp slide 2 vào slide 1.
        p1, p2 = Presentation(), Presentation()
        p1.slides.add_slide(p1.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = 'A'
        p1.slides.add_slide(p1.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = 'B'
        p1.save(a)
        s = p2.slides.add_slide(p2.slide_layouts[6])
        s.shapes.add_textbox(0, 0, 10000, 10000).text = 'A'
        s.shapes.add_textbox(0, 0, 10000, 10000).text = 'B'
        p2.save(b)
        self.assertEqual(compare(a, b)['counts'], {'added': 1, 'slide_removed': 1})

        # Dời chữ từ body sang notes.
        p1, p2 = Presentation(), Presentation()
        s1 = p1.slides.add_slide(p1.slide_layouts[6])
        s1.shapes.add_textbox(0, 0, 10000, 10000).text = 'A'
        s1.shapes.add_textbox(0, 0, 10000, 10000).text = 'B'
        p1.save(a)
        s2 = p2.slides.add_slide(p2.slide_layouts[6])
        s2.shapes.add_textbox(0, 0, 10000, 10000).text = 'A'
        s2.notes_slide.notes_text_frame.text = 'B'
        p2.save(b)
        self.assertEqual(compare(a, b)['counts'], {'removed': 1, 'added': 1})

        # Ẩn slide.
        p1, p2 = Presentation(), Presentation()
        for p in (p1, p2):
            p.slides.add_slide(p.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = 'S1'
            p.slides.add_slide(p.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = 'S2'
        p2.slides[1]._element.set('show', '0')
        p1.save(a)
        p2.save(b)
        self.assertEqual(compare(a, b)['counts'], {'hidden_changed': 1})

        # Chèn slide ở giữa không làm slide sau bị báo khác.
        p1, p2 = Presentation(), Presentation()
        for t in ('S1', 'S2', 'S3'):
            p1.slides.add_slide(p1.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = t
        for t in ('S1', 'Mới', 'S2', 'S3'):
            p2.slides.add_slide(p2.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = t
        p1.save(a)
        p2.save(b)
        self.assertEqual(compare(a, b)['counts'], {'slide_added': 1})

    def test_docx_structured_pipe_channels_changes_drawings_links_merge(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
        r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        # Đụng dấu " | " và đổi số cột, đoạn văn vs bảng.
        self.write_xml_doc(a, '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>A | B</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>C</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        self.write_xml_doc(b, '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B | C</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})
        self.write_xml_doc(a, '<w:p><w:r><w:t>A | B</w:t></w:r></w:p>')
        self.write_xml_doc(b, '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})

        # Dời chữ từ header sang footer.
        self.write_xml_doc(a, '<w:p><w:r><w:t>Thân</w:t></w:r></w:p>', **{'word/header1.xml': f'<w:hdr xmlns:w="{w}"><w:p><w:r><w:t>X</w:t></w:r></w:p></w:hdr>'})
        self.write_xml_doc(b, '<w:p><w:r><w:t>Thân</w:t></w:r></w:p>', **{'word/footer1.xml': f'<w:ftr xmlns:w="{w}"><w:p><w:r><w:t>X</w:t></w:r></w:p></w:ftr>'})
        self.assertEqual(compare(a, b)['counts'], {'removed': 1, 'added': 1})

        # Tracked deletion, drawing, hyperlink URL, merge ô.
        self.write_xml_doc(a, '<w:p><w:r><w:t>Giữ</w:t></w:r><w:del w:author="U"><w:r><w:delText>Cũ</w:delText></w:r></w:del></w:p>')
        self.write_xml_doc(b, '<w:p><w:r><w:t>Giữ</w:t></w:r></w:p>')
        self.assertEqual(compare(a, b)['counts'], {'removed': 1})

        self.write_xml_doc(a, f'<w:p><w:r><w:drawing><wp:inline xmlns:wp="{wp}"><wp:docPr id="1" name="Pic" descr="Logo"/></wp:inline></w:drawing></w:r></w:p>')
        self.write_xml_doc(b, '<w:p/>')
        self.assertEqual(compare(a, b)['counts'], {'removed': 1})

        body_link = f'<w:p xmlns:r="{r}"><w:hyperlink r:id="r1"><w:r><w:t>Xem</w:t></w:r></w:hyperlink></w:p>'
        self.write_xml_doc(a, body_link, **{'word/_rels/document.xml.rels': '<Relationships><Relationship Id="r1" Target="https://a.test"/></Relationships>'})
        self.write_xml_doc(b, body_link, **{'word/_rels/document.xml.rels': '<Relationships><Relationship Id="r1" Target="https://b.test"/></Relationships>'})
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})

        self.write_xml_doc(a, '<w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Gộp</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        self.write_xml_doc(b, '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Gộp</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})

        # Chèn đoạn ở giữa không làm đoạn sau bị báo khác.
        self.write_doc(a, ['Đ1', 'Đ2', 'Đ3'])
        self.write_doc(b, ['Đ1', 'Mới', 'Đ2', 'Đ3'])
        self.assertEqual(compare(a, b)['counts'], {'added': 1})

    def test_xlsx_compare_streams_sheet_by_sheet_and_skips_unmatched_sheets(self):
        from unittest.mock import patch
        from editing import excel_read
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        self.write_book(a, ['S1', 'S2', 'Cũ'], '<c r="A1"><v>1</v></c>')
        self.write_book(b, ['S1', 'S2', 'Mới'], '<c r="A1"><v>1</v></c>')
        seen = []
        real_read_sheet = excel_read._read_sheet
        def spy(*args, **kwargs):
            seen.append(args[2])
            return real_read_sheet(*args, **kwargs)
        with patch.object(excel_read, '_read_sheet', side_effect=spy):
            res = compare(a, b)
        # Chỉ đọc lần lượt từng cặp sheet chung (S1, S1, S2, S2); không nạp sheet chỉ có ở một bên.
        self.assertEqual(seen, ['S1', 'S1', 'S2', 'S2'])
        self.assertEqual(res['counts'], {'sheet_removed': 1, 'sheet_added': 1})

    def test_pptx_compare_detects_smartart_and_comment_changes(self):
        from tests.test_doc_read import DocReadTests
        base, a, b = self.root/'base.pptx', self.root/'a.pptx', self.root/'b.pptx'
        p = Presentation()
        p.slides.add_slide(p.slide_layouts[6]).shapes.add_textbox(0, 0, 10000, 10000).text = 'Slide'
        p.save(base)
        inject = DocReadTests._inject_pptx_parts
        inject(None, base, a, ['Bước 1'], 'Góp ý 1', 'Mới 1')
        inject(None, base, b, ['Bước 1 sửa'], 'Góp ý 1', 'Mới 1')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})
        inject(None, base, b, ['Bước 1'], 'Góp ý 2', 'Mới 1')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})

    def test_xlsx_compare_comments_hyperlinks_defined_names_and_empty_styled_cells(self):
        from unittest.mock import patch
        from editing import compare as cmp_mod, excel_read
        ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        def build(path, *, comment, url, dname, sheet_cells, fill='FFFFFF00'):
            with zipfile.ZipFile(path, 'w') as z:
                z.writestr('xl/workbook.xml',
                           f'<workbook xmlns="{ns}" xmlns:r="{rel}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets>'
                           f'<definedNames><definedName name="Tong">{dname}</definedName></definedNames></workbook>')
                z.writestr('xl/_rels/workbook.xml.rels',
                           '<Relationships><Relationship Id="r1" Target="worksheets/sheet1.xml"/></Relationships>')
                z.writestr('xl/styles.xml',
                           f'<styleSheet xmlns="{ns}"><fonts><font/></fonts>'
                           f'<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="{fill}"/></patternFill></fill></fills>'
                           f'<cellXfs><xf/><xf fillId="1"/></cellXfs></styleSheet>')
                z.writestr('xl/worksheets/sheet1.xml',
                           f'<worksheet xmlns="{ns}" xmlns:r="{rel}"><sheetData><row r="1">{sheet_cells}</row></sheetData>'
                           f'<hyperlinks><hyperlink ref="C1" r:id="h1"/></hyperlinks></worksheet>')
                z.writestr('xl/worksheets/_rels/sheet1.xml.rels',
                           f'<Relationships><Relationship Id="h1" Target="{url}" TargetMode="External"/>'
                           f'<Relationship Id="c1" Type="x/comments" Target="../comments1.xml"/></Relationships>')
                z.writestr('xl/comments1.xml',
                           f'<comments xmlns="{ns}"><authors><author>A</author></authors>'
                           f'<commentList><comment ref="B1" authorId="0"><text><t>{comment}</t></text></comment></commentList></comments>')
        build(a, comment='Cũ', url='https://a.test', dname='S!$A$1', sheet_cells='<c r="A1"><v>1</v></c>')
        build(b, comment='Mới', url='https://b.test', dname='S!$A$2', sheet_cells='<c r="A1"><v>1</v></c><c r="D1" s="1"/>')
        res = compare(a, b)
        self.assertEqual(res['counts'], {'defined_name_changed': 1, 'comment_changed': 1, 'hyperlink_changed': 1})
        res_styled = compare(a, b, {'styles': True})
        self.assertEqual(res_styled['counts'], {'defined_name_changed': 1, 'comment_changed': 1, 'hyperlink_changed': 1, 'added': 1})
        # read --styles không trả ô trống có màu.
        self.assertEqual([c['cell'] for c in excel_read.read(b, {'styles': True})['sheets'][0]['cells']], ['A1'])
        # Giới hạn RAM cho ô trống có định dạng trong compare --styles.
        many = ''.join(f'<c r="E{i}" s="1"/>' for i in range(1, 10))
        build(a, comment='Cũ', url='https://a.test', dname='S!$A$1', sheet_cells='<c r="A1"><v>1</v></c>')
        build(b, comment='Cũ', url='https://a.test', dname='S!$A$1', sheet_cells='<c r="A1"><v>1</v></c>' + many)
        with patch.object(cmp_mod, 'EMPTY_STYLED_LIMIT', 3):
            capped = compare(a, b, {'styles': True})
        self.assertEqual(capped['counts'], {'added': 3})
        self.assertTrue(capped['truncated'])

    def test_docx_link_position_and_run_boundaries(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        linked = '<w:hyperlink w:anchor="Here"><w:r><w:t>X</w:t></w:r></w:hyperlink>'
        plain = '<w:r><w:t>X</w:t></w:r>'
        self.write_xml_doc(a, '<w:p>'+linked+plain+'</w:p>')
        self.write_xml_doc(b, '<w:p>'+plain+linked+'</w:p>')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})
        self.write_xml_doc(b, '<w:p><w:hyperlink w:anchor="Here"><w:r><w:t></w:t></w:r><w:r><w:t>X</w:t></w:r></w:hyperlink>'+plain+'</w:p>')
        self.assertTrue(compare(a, b)['identical_content'])
        table = lambda first, second: '<w:tbl><w:tr><w:tc><w:p>'+first+'</w:p><w:p>'+second+'</w:p></w:tc></w:tr></w:tbl>'
        self.write_xml_doc(a, table(linked, plain))
        self.write_xml_doc(b, table(plain, linked))
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})

    def test_docx_header_link_uses_own_relationships(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        header = f'<w:hdr xmlns:w="{w}" xmlns:r="{r}"><w:p><w:hyperlink r:id="r1"><w:r><w:t>X</w:t></w:r></w:hyperlink></w:p></w:hdr>'
        for path, url in ((a, 'https://a.test'), (b, 'https://b.test')):
            self.write_xml_doc(path, '<w:p/>', **{
                'word/header1.xml': header,
                'word/_rels/header1.xml.rels': f'<Relationships><Relationship Id="r1" Target="{url}"/></Relationships>',
                'word/_rels/document.xml.rels': '<Relationships><Relationship Id="r1" Target="https://wrong.test"/></Relationships>'})
        from editing.doc_read import read_docx
        self.assertEqual(read_docx(b, {'styles': True})['headers'][0]['runs'][0]['link'], 'https://b.test')
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})

    def test_xlsx_distinguishes_boolean_error_from_values(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        for old, new in (('<c r="A1" t="b"><v>1</v></c>', '<c r="A1"><v>1</v></c>'),
                         ('<c r="A1" t="e"><v>#N/A</v></c>', '<c r="A1" t="str"><v>#N/A</v></c>')):
            self.write_book(a, ['S'], old)
            self.write_book(b, ['S'], new)
            self.assertEqual(compare(a, b)['counts'], {'changed': 1})

    def test_xlsx_truncated_equal_is_unknown(self):
        from unittest.mock import patch
        from editing import compare as cmp_mod
        a = self.root/'a.xlsx'
        self.write_book(a, ['S'], '<c r="A1" s="1"/><c r="B1" s="1"/>')
        with zipfile.ZipFile(a, 'a') as z:
            z.writestr('xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts><font/><font><b/></font></fonts><cellXfs><xf/><xf fontId="1"/></cellXfs></styleSheet>')
        with patch.object(cmp_mod, 'EMPTY_STYLED_LIMIT', 1):
            res = compare(a, a, {'styles': True})
        self.assertTrue(res['truncated'])
        self.assertIsNone(res['identical_content'])

    def test_docx_external_link_fragment_change(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        for path, anchor in ((a, 'One'), (b, 'Two')):
            body = f'<w:p xmlns:r="{r}"><w:hyperlink r:id="r1" w:anchor="{anchor}"><w:r><w:t>X</w:t></w:r></w:hyperlink></w:p>'
            self.write_xml_doc(path, body, **{'word/_rels/document.xml.rels': '<Relationships><Relationship Id="r1" Target="https://example.com"/></Relationships>'})
        self.assertEqual(compare(a, b)['counts'], {'changed': 1})
