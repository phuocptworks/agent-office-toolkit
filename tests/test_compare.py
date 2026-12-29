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

    def tao_bang(self, path, rows, *, comment=None, link=None, merge=None, fill=False):
        """Tệp tổng hợp có thể tái tạo, không dùng dữ liệu công ty."""
        from openpyxl import Workbook
        from openpyxl.comments import Comment
        from openpyxl.styles import PatternFill
        book = Workbook()
        sheet = book.active
        sheet.title = 'Yêu cầu'
        for row in rows:
            sheet.append(row)
        if comment:
            sheet[comment[0]].comment = Comment(comment[1], 'Người thử')
        if link:
            sheet[link[0]].hyperlink = link[1]
        if merge:
            sheet.merge_cells(merge)
        if fill:
            sheet[fill].fill = PatternFill('solid', fgColor='FF0000')
        book.save(path)
        book.close()

    def test_chen_dau_giua_cuoi_va_xoa_hang(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        rows = [[f'K{i}', f'Nội dung {i}', 'Mở'] for i in range(8)]
        for index in (0, 3, 8):
            with self.subTest(index=index):
                updated = rows[:index] + [['KM', 'Thêm', 'Mở']] + rows[index:]
                self.tao_bang(a, rows)
                self.tao_bang(b, updated)
                result = compare(a, b)
                self.assertEqual(result['counts'], {'row_added': 1})
                self.assertEqual(result['differences'][0]['row'], index + 1)
                self.assertEqual(result['differences'][0]['new'][f'A{index+1}']['value'], 'KM')
                self.assertEqual(compare(b, a)['counts'], {'row_removed': 1})
        self.assertGreater(compare(a, b, {'by_position': True})['counts'].get('added', 0), 0)

    def test_chen_ke_hang_sua_va_dia_chi_cu(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        rows = [[f'K{i}', f'Nội dung {i}', 'Mở'] for i in range(8)]
        new = [r[:] for r in rows]
        new.insert(3, ['KM', 'Mới', 'Mở'])
        new[4][2] = 'Đóng'
        self.tao_bang(a, rows)
        self.tao_bang(b, new)
        result = compare(a, b)
        self.assertEqual(result['counts'], {'row_added': 1, 'changed': 1})
        change = next(d for d in result['differences'] if d['type'] == 'changed')
        self.assertEqual((change['cell'], change['old_cell']), ('C5', 'C4'))
        self.assertEqual(change['old'], {'value': 'Mở'})
        self.assertEqual(change['new'], {'value': 'Đóng'})
        self.tao_bang(b, rows[:3] + [rows[3][:2] + ['Đóng']] + rows[4:])
        self.assertNotIn('old_cell', compare(a, b)['differences'][0])

    def test_cong_thuc_dich_hang_va_sua_that(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        rows = [[f'K{i}', i, f'=$B${i+1}+B{i+1}'] for i in range(1, 8)]
        # Dùng tham chiếu cả trước và sau hàng chèn, kể cả tuyệt đối và vùng.
        rows[0][2] = '=SUM(B1:B7)+$B$5+"B5"'
        updated = [r[:] for r in rows]
        updated.insert(3, ['KM', 10, None])
        from editing.excel import map_validation_formula
        op = {'op': 'insert_rows', 'sheet': 'Yêu cầu', 'index': 4, 'count': 1}
        for i, row in enumerate(rows):
            updated[i + (i >= 3)][2] = '=' + map_validation_formula(row[2].lstrip('='), 'Yêu cầu', op)
        self.tao_bang(a, rows)
        self.tao_bang(b, updated)
        self.assertEqual(compare(a, b)['counts'], {'row_added': 1})
        self.assertEqual(compare(b, a)['counts'], {'row_removed': 1})
        updated[5][2] += '+1'
        self.tao_bang(b, updated)
        result = compare(a, b)
        self.assertEqual(result['counts'], {'row_added': 1, 'changed': 1})
        self.assertEqual(next(d for d in result['differences'] if d['type'] == 'changed')['old_cell'], 'C5')

    def test_metadata_va_styles_tren_hang_dich(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        rows = [[f'K{i}', f'Nội dung {i}', 'Mở'] for i in range(8)]
        self.tao_bang(a, rows, comment=('B5', 'Ghi chú'), link=('B6', 'https://a.test'), merge='D5:E6', fill='C5')
        updated = rows[:3] + [['KM', 'Thêm', 'Mở']] + rows[3:]
        self.tao_bang(b, updated, comment=('B6', 'Ghi chú'), link=('B7', 'https://a.test'), merge='D6:E7', fill='C6')
        self.assertEqual(compare(a, b, {'styles': True})['counts'], {'row_added': 1})
        self.tao_bang(b, updated, comment=('B6', 'Sửa'), link=('B7', 'https://b.test'), merge='D6:F7', fill='C7')
        counts = compare(a, b, {'styles': True})['counts']
        self.assertEqual(counts['comment_changed'], 1)
        self.assertEqual(counts['hyperlink_changed'], 1)
        self.assertEqual(counts['merged_changed'], 1)
        self.assertEqual(counts['changed'], 2)

    def test_hang_lap_trong_va_sheet_khac_nhau_quay_ve_vi_tri(self):
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        for rows, updated in (([['Lặp', 'X']]*200, [['Lặp', 'X']]*201),
                              ([[None], ['Lặp']]*100, [[None], ['Lặp']]*101),
                              ([[f'Cũ{i}'] for i in range(200)], [[f'Mới{i}'] for i in range(200)])):
            self.tao_bang(a, rows)
            self.tao_bang(b, updated)
            result = compare(a, b)
            self.assertEqual(result['alignment_fallbacks'][0]['sheet'], 'Yêu cầu')
            self.assertEqual(result['differences'], compare(a, b, {'by_position': True})['differences'])

    def test_sheet_100000_hang_co_gioi_han_thoi_gian(self):
        import time
        from editing.compare import _row_pairs
        # Đo chính thuật toán căn hàng để tránh nhiễu thời gian ghi ZIP/đọc XML.
        before = {i: {'A': {'value': f'K{i}'}, 'B': {'value': 'Mở'}} for i in range(1, 100001)}
        after = {i + (i >= 50000): row for i, row in before.items()}
        after[50000] = {'A': {'value': 'Mới'}}
        start = time.monotonic()
        pairs = _row_pairs(before, after)
        self.assertLess(time.monotonic() - start, 12, 'Căn 100.000 hàng phải có chi phí gần tuyến tính')
        self.assertEqual(len(pairs), 100001)
        self.assertIn((None, 50000), pairs)
        before = {i: {'A': {'value': 'Lặp'}} for i in range(1, 100001)}
        after = {**before, 100001: {'A': {'value': 'Lặp'}}}
        start = time.monotonic()
        self.assertIsNone(_row_pairs(before, after))
        self.assertLess(time.monotonic() - start, 8)

    def test_de_muc_word_noi_dung_bang_va_style_ke_thua(self):
        from docx.enum.style import WD_STYLE_TYPE
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        a, b = self.root/'a.docx', self.root/'b.docx'
        for path, word in ((a, 'Cũ'), (b, 'Mới')):
            doc = Document()
            doc.add_paragraph(word)
            heading = doc.styles['Heading 1']
            heading.name = 'Tiêu đề 1'
            doc.add_paragraph('2. Yêu cầu', heading)
            custom = doc.styles.add_style('Đề mục riêng', WD_STYLE_TYPE.PARAGRAPH)
            custom.base_style = doc.styles['Heading 2']
            doc.add_paragraph('2.1 Tham số', custom)
            doc.add_paragraph(word)
            doc.add_table(rows=1, cols=1).cell(0, 0).text = word
            p = doc.add_paragraph('Phụ lục')
            level = OxmlElement('w:outlineLvl'); level.set(qn('w:val'), '0')
            p._p.get_or_add_pPr().append(level)
            doc.add_paragraph(word)
            doc.save(path)
        result = compare(a, b)
        self.assertEqual(result['counts'], {'changed': 4})
        self.assertNotIn('section', result['differences'][0]['new_at'])
        for item in result['differences'][1:3]:
            self.assertEqual(item['old_at']['section'], '2. Yêu cầu > 2.1 Tham số')
            self.assertEqual(item['new_at']['section'], '2. Yêu cầu > 2.1 Tham số')
        self.assertEqual(result['differences'][3]['new_at']['section'], 'Phụ lục')

    def test_bao_cao_markdown_hai_ngon_ngu_va_cat_danh_sach(self):
        from editing.compare import markdown_report
        receipt = {'counts': {'changed': 2}, 'truncated': True, 'differences': [
            {'type': 'changed', 'sheet': 'S|1', 'cell': 'A2', 'old_cell': 'A1', 'old': 'Tiền tố ' * 60 + 'Cũ|xuống\ndòng', 'new': 'Tiền tố ' * 60 + 'Mới'}]}
        vi, en = markdown_report(receipt, 'vi'), markdown_report(receipt)
        self.assertIn('Tổng số khác biệt: 2', vi)
        self.assertIn('Total differences: 2', en)
        self.assertIn('Cũ&#124;xuống<br>dòng', vi)
        self.assertIn('[đã rút gọn]', vi)
        self.assertIn('…', vi)
        self.assertIn('--limit', vi)
        self.assertIn('A1 → A2', vi)
        self.assertIn('## S&#124;1', vi)

    def test_cli_report_force_va_by_position(self):
        import subprocess
        import json
        a, b, report = self.root/'a.xlsx', self.root/'b.xlsx', self.root/'bao-cao.md'
        rows = [[f'K{i}', 'Mở'] for i in range(8)]
        self.tao_bang(a, rows)
        self.tao_bang(b, [['KM', 'Mới']] + rows)
        cmd = [sys.executable, '-P', str(ROOT/'office.py'), 'compare', '--input', str(b), '--against', str(a), '--report', str(report), '--lang', 'vi']
        run = subprocess.run(cmd, capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        result = json.loads(run.stdout)
        self.assertEqual(result['counts'], {'row_added': 1})
        self.assertIn('Báo cáo so sánh', report.read_text())
        original = report.read_bytes()
        run = subprocess.run(cmd, capture_output=True, text=True)
        self.assertNotEqual(run.returncode, 0)
        self.assertEqual(report.read_bytes(), original)
        run = subprocess.run(cmd + ['--force', '--by-position', '--limit', '1'], capture_output=True, text=True)
        self.assertEqual(run.returncode, 0, run.stderr)
        result = json.loads(run.stdout)
        self.assertTrue(result['truncated'])
        self.assertGreater(result['counts']['changed'], 1)
        self.assertEqual(Path(result['report_backup']).read_bytes(), original)
        self.assertIn('--limit', report.read_text())


    def test_cong_thuc_lien_sheet_va_cu_phap_khong_ho_tro(self):
        from openpyxl import Workbook
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        for path, shifted in ((a, False), (b, True)):
            book = Workbook()
            summary = book.active
            summary.title = 'Tổng'
            summary.append(['K', "='Dữ liệu'!$B$" + ('5' if shifted else '4')])
            sheet = book.create_sheet('Dữ liệu')
            for i in range(8):
                if shifted and i == 2:
                    sheet.append(['Mới', 50])
                sheet.append([f'K{i}', i])
            book.save(path)
            book.close()
        self.assertEqual(compare(a, b)['counts'], {'row_added': 1})
        self.tao_bang(a, [['K', '=SUM(Table1[Giá trị])']])
        self.tao_bang(b, [['K', '=SUM(Table1[Giá trị])']])
        self.assertTrue(compare(a, b)['identical_content'])

    def test_xlsx_100000_hang_doc_file_va_gioi_han(self):
        import time
        # Ghi XML thưa để kiểm cả reader và compare, không tính chi phí tạo fixture.
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        for path, shift in ((a, False), (b, True)):
            cells = ''.join(f'<c r="A{i + int(shift and i >= 50000)}"><v>{i}</v></c>' for i in range(1, 100001))
            if shift:
                cells += '<c r="A50000"><v>999999</v></c>'
            self.write_book(path, ['Lớn'], cells)
        start = time.monotonic()
        result = compare(a, b, {'limit': 1})
        self.assertEqual(result['counts'], {'row_added': 1})
        self.assertFalse(result['truncated'])
        self.assertLess(time.monotonic() - start, 30, 'Đọc và so sheet 100.000 hàng phải có giới hạn thời gian')

    def test_de_muc_outline_trong_style_va_ten_ban_dia(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        styles = f'<w:styles xmlns:w="{w}"><w:style w:styleId="Local"><w:name w:val="Überschrift 1"/></w:style><w:style w:styleId="Custom"><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>'
        for path, value in ((a, 'Trước'), (b, 'Sau')):
            self.write_xml_doc(path, '<w:p><w:pPr><w:pStyle w:val="Local"/></w:pPr><w:r><w:t>Cha</w:t></w:r></w:p>'
                               '<w:p><w:pPr><w:pStyle w:val="Custom"/></w:pPr><w:r><w:t>Con</w:t></w:r></w:p>'
                               f'<w:p><w:r><w:t>{value}</w:t></w:r></w:p>', **{'word/styles.xml': styles})
        self.assertEqual(compare(a, b)['differences'][0]['new_at']['section'], 'Cha > Con')


    def test_marker_chi_dich_so_doan_va_di_chuyen_that(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        p = lambda text: f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
        marked = lambda text: ('<w:p><w:bookmarkStart w:id="7" w:name="Moc"/>'
                               f'<w:r><w:t>{text}</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>')
        field = '<w:p><w:fldSimple w:instr=" REF Moc "><w:r><w:t>Kết quả</w:t></w:r></w:fldSimple></w:p>'
        complex_field = ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                         '<w:r><w:instrText> REF Moc </w:instrText></w:r>'
                         '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                         '<w:r><w:t>Kết quả dài</w:t></w:r></w:p>'
                         '<w:p><w:r><w:t>Tiếp</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        # Đoạn lặp kiểm tra việc ghép theo chuỗi thay vì map theo tên/nội dung.
        old = marked('Lặp') + marked('Lặp') + field + complex_field + p('Đích khác')
        self.write_xml_doc(a, old)
        self.write_xml_doc(b, p('Chèn phía trên') + old)
        shifted = compare(a, b)
        self.assertEqual(shifted['counts'], {'added': 1})
        self.assertFalse(any('bookmark' in d.get('old', {}) or 'field' in d.get('old', {})
                             for d in shifted['differences'] if isinstance(d.get('old'), dict)))
        self.write_xml_doc(a, marked('Nguồn') + p('Đích khác'))
        self.write_xml_doc(b, p('Nguồn') + marked('Đích khác'))
        moved = compare(a, b)['differences']
        self.assertEqual(len(moved), 2)
        self.assertEqual(moved[0]['old_at']['paragraph'], 1)
        self.assertEqual(moved[0]['new_at']['paragraph'], 2)

    def test_muc_luc_chi_doi_so_trang(self):
        from editing.compare import markdown_report
        a, b = self.root/'a.docx', self.root/'b.docx'
        line = lambda title, page: ('<w:p><w:r><w:t>' + title + '</w:t><w:tab/></w:r>'
                                    '<w:fldSimple w:instr=" PAGEREF _Toc1 "><w:r><w:t>' + page + '</w:t></w:r></w:fldSimple></w:p>')
        self.write_xml_doc(a, line('Mô tả', '11') + line('Sơ đồ', '12') + line('Bảng', '13'))
        self.write_xml_doc(b, line('Mô tả', '15') + line('Sơ đồ mới', '16') + line('Bảng', '13'))
        report = markdown_report(compare(a, b), 'vi')
        self.assertIn('Mục lục: 1 dòng chỉ đổi số trang', report)
        self.assertNotIn('Mô tả\t', report)
        self.assertIn('Sơ đồ mới', report)
        self.assertIn('field: PAGEREF', report)
        self.assertNotIn('offset', report)

    def test_field_doi_ket_qua_va_section_marker(self):
        a, b = self.root/'a.docx', self.root/'b.docx'
        for path, result in ((a, 'Cũ'), (b, 'Mới')):
            self.write_xml_doc(path, '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Cha</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>Con</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:p>'
                f'<w:tbl><w:tr><w:tc><w:p><w:bookmarkStart w:id="1" w:name="{result}"/>'
                '<w:fldSimple w:instr=" REF Moc "><w:r><w:t>' + result + '</w:t></w:r></w:fldSimple>'
                '<w:bookmarkEnd w:id="1"/></w:p></w:tc></w:tr></w:tbl>')
        result = compare(a, b)
        markers = [d for d in result['differences'] if isinstance(d.get('old'), dict)]
        self.assertEqual(len(markers), 3)
        self.assertTrue(any('field' in d['old'] for d in markers))
        for item in markers:
            self.assertEqual(item['old_at']['section'], 'Cha > Con')
            self.assertEqual(item['new_at']['section'], 'Cha > Con')
            self.assertEqual(item['new_at']['paragraph'], 4)

    def test_vi_tri_va_loai_thay_doi_theo_ngon_ngu(self):
        from editing.compare import markdown_report
        receipt = {'counts': {'changed': 4, 'added': 1, 'removed': 1, 'recalculated': 1, 'row_added': 1},
                   'truncated': False, 'differences': [
            {'type': 'changed', 'old_at': {'paragraph': 82, 'part': 'word/document.xml'},
             'new_at': {'paragraph': 82, 'part': 'word/document.xml'}, 'old': 'A', 'new': 'B'},
            {'type': 'changed', 'old_at': {'table': 2, 'row': 9}, 'new_at': {'table': 2, 'row': 10}, 'old': 'A', 'new': 'B'},
            {'type': 'added', 'new_at': {'comment': 201}, 'new': 'Mới'},
            {'type': 'removed', 'old_at': {'paragraph': 9}, 'old': 'Cũ'},
            {'type': 'row_added', 'row': 5, 'new': 'Hàng'},
            {'type': 'changed', 'cell': 'D5', 'old_cell': 'D4', 'old': 'A', 'new': 'B'}]}
        vi, en = markdown_report(receipt, 'vi'), markdown_report(receipt, 'en')
        for value in ('Đoạn 82 (sửa)', 'Bảng 2, hàng 9 → Bảng 2, hàng 10', 'Bình luận 201 (thêm)',
                      'Đoạn 9 (xóa)', 'Hàng 5 (thêm hàng)', 'D4 → D5', '- tính lại: 1', '- sửa: 4'):
            self.assertIn(value, vi)
        for value in ('Paragraph 82', 'Table 2, row 9', 'Comment 201'):
            self.assertIn(value, en)
        self.assertNotIn('82 →', vi)
        self.assertNotIn('{}', vi)

    def test_gia_tri_thuan_cong_thuc_style_va_escape(self):
        from editing.compare import markdown_report
        receipt = {'counts': {'changed': 3}, 'truncated': False, 'differences': [
            {'type': 'changed', 'cell': 'A1', 'old': {'value': 'A|<B>\nC\\D'}, 'new': {'value': 'E'}},
            {'type': 'changed', 'cell': 'B1', 'old': {'formula': 'SUM(A1:A2)'}, 'new': {'formula': 'SUM(A1:A3)'}},
            {'type': 'changed', 'cell': 'C1', 'old': {'style': {'bold': False}}, 'new': {'style': {'bold': True}}}]}
        report = markdown_report(receipt, 'vi')
        self.assertIn('A&#124;&lt;B&gt;<br>C&#92;D', report)
        self.assertIn('| SUM(A1:A2) | SUM(A1:A3) |', report)
        self.assertIn('style: bold: True', report)
        self.assertNotIn('"value"', report)
        self.assertNotIn('&#92;n', report)
        self.assertEqual(receipt['differences'][0]['old']['value'], 'A|<B>\nC\\D')

    def test_sua_mot_tu_o_ky_tu_5000_va_ngan_sach_30000(self):
        import time
        from editing.compare import markdown_report
        a, b = self.root/'a.xlsx', self.root/'b.xlsx'
        old = 'a ' * 2500 + 'CŨ ' + 'z ' * 12498
        new = old.replace('CŨ', 'MỚI')
        self.tao_bang(a, [[old]])
        self.tao_bang(b, [[new]])
        receipt = compare(a, b)
        start = time.monotonic()
        report = markdown_report(receipt, 'vi')
        self.assertLess(time.monotonic() - start, 1)
        self.assertIn('CŨ', report)
        self.assertIn('MỚI', report)
        self.assertIn('…', report)
        self.assertLess(len(report), 1000)
        self.assertEqual(receipt['differences'][0]['old']['value'], old)
        old = ('a ' * 1800 + 'CŨ ') * 8
        new = old.replace('CŨ', 'MỚI THÊM')
        receipt['differences'][0].update(old={'value': old}, new={'value': new})
        start = time.monotonic()
        report = markdown_report(receipt, 'vi')
        self.assertLess(time.monotonic() - start, 1)
        self.assertIn('còn 2 đoạn khác biệt', report)
        self.assertLess(len(report), 1600)

    def test_nhieu_doan_sua_hien_sau_doan_va_dem_phan_con_lai(self):
        from editing.compare import markdown_report
        old = ('ngữ cảnh ' * 15).join(f'Cũ{i}' for i in range(8))
        new = old
        for i in range(8):
            new = new.replace(f'Cũ{i}', f'Mới{i}')
        receipt = {'counts': {'changed': 1}, 'truncated': False, 'differences': [
            {'type': 'changed', 'cell': 'A1', 'old': {'value': old}, 'new': {'value': new}}]}
        report = markdown_report(receipt, 'vi')
        for i in range(6):
            self.assertIn(f'Cũ{i}', report)
            self.assertIn(f'Mới{i}', report)
        self.assertIn('còn 2 đoạn khác biệt', report)
        self.assertNotIn('Cũ7', report)
        # Thêm từ giữa các đoạn lặp vẫn phải tìm đủ mảnh, không gộp cả ô.
        receipt['differences'][0]['new']['value'] = new.replace('Mới', 'Đã sửa Mới')
        report = markdown_report(receipt, 'vi')
        self.assertIn('còn 2 đoạn khác biệt', report)
        self.assertNotIn('Cũ7', report)
        self.assertNotIn('Mới7', report)
        self.assertLess(len(report), 1600)
