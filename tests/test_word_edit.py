"""Ca kiểm thử DOCX: nội dung nhiều run, cấu trúc, ảnh và từ chối thao tác nguy hiểm."""

from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
try:
    import lxml, docx, pptx, PIL  # noqa: F401
except ImportError as exc:
    raise unittest.SkipTest(
        "Editing dependencies absent; run .venv/bin/python -P -m unittest discover -s tests -v"
    ) from exc
from editing import word
from docx import Document
from PIL import Image


class WordEditTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory(prefix="office-word-tests-")
        cls.base = Path(cls.tmp.name)
        cls.source = cls.base / "input.docx"
        subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "create",
                "--format",
                "docx",
                "--input",
                str(ROOT / "native/examples/brief.docx.json"),
                "--output",
                str(cls.source),
            ],
            check=True,
            capture_output=True,
        )
        cls.png = cls.base / "image.png"
        Image.new("RGB", (40, 30), "blue").save(cls.png)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def run_edit(self, ops, checks=(), source=None):
        output = self.base / (self._testMethodName + ".docx")
        spec = {"schema_version": 1, "operations": ops, "checks": list(checks)}
        src = source or self.source
        word.edit(src, output, spec)
        report = word.verify(src, output, spec)
        self.assertTrue(report["valid"])
        return Document(output), output

    def test_cross_runs_placeholder_preserves_styles(self):
        source = self.base / "runs.docx"
        d = Document(self.source)
        p = d.paragraphs[0]
        p.clear()
        p.add_run("A {{na").bold = True
        p.add_run("me}} Z").italic = True
        d.save(source)
        d, out = self.run_edit(
            [{"op": "replace_placeholders", "values": {"name": "Việt Nam"}, "expected_count": 1}],
            source=source,
        )
        self.assertEqual(d.paragraphs[0].text, "A Việt Nam Z")
        self.assertTrue(d.paragraphs[0].runs[0].bold)
        self.assertTrue(d.paragraphs[0].runs[1].italic)
        with ZipFile(out) as z:
            self.assertIn("Việt Nam", z.read("word/document.xml").decode())

    def test_repeated_and_unicode_replacement(self):
        d, out = self.run_edit(
            [
                {"op": "set_text", "target": {"paragraph": 1}, "text": "abc abc tiếng Việt 😀"},
                {"op": "replace_text", "find": "abc", "replace": "x", "expected_count": 2},
            ]
        )
        self.assertEqual(d.paragraphs[0].text, "x x tiếng Việt 😀")

    def test_blocks_insert_clone_move_delete(self):
        d, out = self.run_edit(
            [
                {"op": "insert_paragraph", "before": 2, "text": "QA", "format": {"heading": 2}},
                {"op": "clone_block", "block": 2, "before": 7},
                {"op": "move_block", "block": 2, "before": 7},
                {"op": "delete_block", "block": 6},
            ],
            [{"kind": "paragraph_count", "count": 5}, {"kind": "table_count", "count": 1}],
        )
        self.assertEqual(d.paragraphs[-1].text, "QA")
        self.assertEqual(d.paragraphs[-1].style.name, "Heading 2")

    def test_table_rows_columns_merge_format(self):
        d, out = self.run_edit(
            [
                {"op": "insert_row", "table": 1, "row": 2, "values": ["A", "B"]},
                {"op": "insert_column", "table": 1, "col": 2, "width": 1, "values": ["X", "Y", "Z"]},
                {"op": "delete_row", "table": 1, "row": 3},
                {"op": "delete_column", "table": 1, "col": 3},
                {
                    "op": "set_cell",
                    "table": 1,
                    "row": 2,
                    "col": 2,
                    "text": "QA",
                    "format": {"fill": "FF0000", "font": {"bold": True}, "align": "center"},
                },
                {"op": "merge_cells", "table": 1, "row": 1, "col": 1, "end_row": 1, "end_col": 2},
            ]
        )
        self.assertEqual(len(d.tables[0].rows), 2)
        self.assertEqual(len(d.tables[0].columns), 2)
        self.assertEqual(d.tables[0].cell(2 - 1, 2 - 1).text, "QA")
        self.assertTrue(d.tables[0].cell(1, 1).paragraphs[0].runs[0].bold)

    def test_images_replace_resize_position_delete(self):
        ops = [
            {"op": "add_image", "target": {"paragraph": 2}, "path": str(self.png), "width": 1, "height": 0.7},
            {"op": "replace_image", "image": 1, "path": str(self.png), "width": 1.2},
            {"op": "format_image", "image": 1, "height": 1, "position": {"x": 1, "y": 2, "wrap": "square"}},
        ]
        d, out = self.run_edit(ops, [{"kind": "image_count", "count": 1}])
        report = word.inspect(out)
        self.assertTrue(report["images"][0]["floating"])
        self.assertEqual(report["images"][0]["width"], 1.2)
        result = self.base / "deleted.docx"
        spec = {"schema_version": 1, "operations": [{"op": "delete_image", "image": 1}]}
        word.edit(out, result, spec)
        self.assertEqual(len(word.inspect(result)["images"]), 0)

    def test_sections_header_footer_page_numbers(self):
        d, out = self.run_edit(
            [
                {"op": "format_section", "section": 1, "format": {"left_margin": 0.8, "right_margin": 0.8}},
                {
                    "op": "add_section",
                    "start": "new_page",
                    "format": {"orientation": "landscape", "page_width": 11, "page_height": 8.5},
                },
                {"op": "set_header", "section": 2, "text": "Đầu trang", "align": "right"},
                {"op": "set_footer", "section": 2, "text": "Trang "},
                {"op": "add_page_number", "section": 2},
                {"op": "page_break", "target": {"paragraph": 1}},
            ],
            [{"kind": "section_count", "count": 2}],
        )
        self.assertIn("Đầu trang", d.sections[1].header.paragraphs[0].text)
        with ZipFile(out) as z:
            self.assertTrue(any(b"PAGE" in z.read(n) for n in z.namelist() if n.startswith("word/footer")))

    def test_run_format_and_cell_target(self):
        d, out = self.run_edit(
            [
                {
                    "op": "insert_run",
                    "target": {"paragraph": 1},
                    "run": 1,
                    "text": "QA ",
                    "format": {"color": "FF0000", "size_pt": 14},
                },
                {"op": "format_run", "target": {"paragraph": 1}, "run": 1, "format": {"italic": True}},
                {"op": "delete_run", "target": {"paragraph": 1}, "run": 2},
                {
                    "op": "set_text",
                    "target": {"table": 1, "row": 1, "col": 1, "paragraph": 1},
                    "text": "Ô bảng",
                },
            ]
        )
        self.assertEqual(d.paragraphs[0].text, "QA ")
        self.assertEqual(d.tables[0].cell(0, 0).text, "Ô bảng")

    def test_invalid_specs_do_not_write(self):
        cases = [
            [],
            [{"op": "missing"}],
            [{"op": "replace_text", "find": "", "replace": "x"}],
            [{"op": "replace_text", "find": "NO MATCH", "replace": "x"}],
            [{"op": "set_text", "target": {"paragraph": 0}, "text": "x"}],
            [{"op": "insert_paragraph", "before": 1, "text": "x", "extra": 1}],
            [{"op": "format_section", "section": 1, "format": {"left_margin": 20}}],
            [
                {
                    "op": "format_paragraph",
                    "target": {"paragraph": 1},
                    "format": {"numbering": {"num_id": 9999}},
                }
            ],
        ]
        for i, ops in enumerate(cases):
            target = self.base / f"bad-{i}.docx"
            with self.subTest(i=i), self.assertRaises(ValueError):
                word.edit(self.source, target, {"schema_version": 1, "operations": ops})
            self.assertFalse(target.exists())

    def test_merge_refuses_row_mutation(self):
        d, out = self.run_edit(
            [{"op": "merge_cells", "table": 1, "row": 1, "col": 1, "end_row": 1, "end_col": 2}]
        )
        with self.assertRaisesRegex(ValueError, "merged"):
            word.edit(
                out,
                self.base / "bad-merge.docx",
                {"schema_version": 1, "operations": [{"op": "delete_row", "table": 1, "row": 1}]},
            )

    def test_define_numbering_and_format(self):
        d, out = self.run_edit(
            [
                {
                    "op": "define_numbering",
                    "num_id": 10,
                    "abstract_id": 10,
                    "levels": [{"level": 0, "format": "decimal", "text": "%1."}],
                },
                {
                    "op": "format_paragraph",
                    "target": {"paragraph": 1},
                    "format": {"numbering": {"num_id": 10, "level": 0}},
                },
            ]
        )
        self.assertEqual(d.paragraphs[0]._p.pPr.numPr.numId.val, 10)
        with ZipFile(out) as z:
            self.assertIn(b"%1.", z.read(str(d.part.numbering_part.partname).lstrip("/")))

    def test_inherited_footer_page_number_preserves_content(self):
        d, out = self.run_edit(
            [
                {"op": "set_footer", "section": 1, "text": "Chân trang gốc"},
                {"op": "add_section"},
                {"op": "add_page_number", "section": 2},
            ]
        )
        self.assertEqual(d.sections[0].footer.paragraphs[0].text, "Chân trang gốc")
        self.assertEqual(d.sections[1].footer.paragraphs[0].text, "Chân trang gốc")
        self.assertFalse(d.sections[1].footer.is_linked_to_previous)
        self.assertFalse(d.sections[0].footer._element.xpath(".//w:fldSimple"))
        self.assertTrue(d.sections[1].footer._element.xpath(".//w:fldSimple"))

    def test_dangling_relationship_and_xml_rejected(self):
        from editing.doc_common import archive_verify

        bad = self.base / "dangling.docx"
        with ZipFile(self.source) as src, ZipFile(bad, "w") as dst:
            for name in src.namelist():
                data = src.read(name)
                if name == "word/_rels/document.xml.rels":
                    data = data.replace(b'Target="styles.xml"', b'Target="missing.xml"')
                dst.writestr(name, data)
        with self.assertRaisesRegex(ValueError, "Dangling"):
            archive_verify(bad)

    def test_archive_reference_order_and_id_checks(self):
        from editing.doc_common import archive_verify

        ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        path = self.base / "refs.docx"
        rel = '<Relationship Id="r1" Target="target.xml"/>'
        for attr in ("embed", "id", "link"):
            for reverse in (False, True):
                for ref, links, error in (("r1", rel, None), ("r2", rel, "Dangling"), ("r1", rel * 2, "Duplicate")):
                    parts = [
                        ("word/document.xml", f'<doc xmlns:x="{ns}" x:{attr}="{ref}"/>'),
                        ("word/_rels/document.xml.rels", f"<Relationships>{links}</Relationships>"),
                        ("word/target.xml", "<target/>"),
                    ]
                    with ZipFile(path, "w") as z:
                        for name, data in (reversed(parts) if reverse else parts):
                            z.writestr(name, data)
                    if error:
                        with self.assertRaisesRegex(ValueError, error):
                            archive_verify(path)
                    else:
                        self.assertEqual(archive_verify(path)["internal_relationships"], 1)

    def test_negative_verify(self):
        with self.assertRaises(ValueError):
            word.verify(None, self.source, {"checks": [{"kind": "paragraph_count", "count": 999}]})

    def test_text_edits_refuse_note_reference_and_special_runs(self):
        from docx.oxml import parse_xml
        from docx.oxml.ns import qn
        for tag in ('footnoteReference', 'endnoteReference', 'commentReference', 'pict'):
            d = Document(self.source)
            p = d.paragraphs[0]
            p.clear()
            p._p.append(parse_xml(f'<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:{tag} w:id="1"/></w:r>'))
            source = self.base / 'special.docx'
            d.save(source)
            for op in ({'op':'set_text','text':'Mới'},
                       {'op':'format_run','run':1,'format':{'bold':True},'text':'Mới'},
                       {'op':'delete_run','run':1}):
                output = self.base / 'special-out.docx'
                output.unlink(missing_ok=True)
                with self.subTest(tag=tag, op=op['op']), self.assertRaises(ValueError):
                    word.edit(source, output, {'schema_version':1,'operations':[{**op,'target':{'paragraph':1}}]})
                self.assertFalse(output.exists())

    def test_set_cell_refuses_markers_or_revisions_in_later_paragraphs(self):
        from docx.oxml import parse_xml
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        for markup in ('<w:bookmarkStart w:id="1" w:name="B"/><w:r><w:t>Giữ</w:t></w:r><w:bookmarkEnd w:id="1"/>',
                       '<w:ins w:id="1"><w:r><w:t>Giữ</w:t></w:r></w:ins>'):
            d = Document(self.source)
            d.tables[0].cell(0,0)._tc.append(parse_xml(f'<w:p xmlns:w="{ns}">{markup}</w:p>'))
            source = self.base/'cell-special.docx'
            d.save(source)
            output = self.base/'cell-special-out.docx'
            output.unlink(missing_ok=True)
            with self.subTest(markup=markup), self.assertRaises(ValueError):
                word.edit(source,output,{'schema_version':1,'operations':[{'op':'set_cell','table':1,'row':1,'col':1,'text':'Mới'}]})
            self.assertFalse(output.exists())

    def test_replace_refuses_revisions_and_cross_paragraph_field_results(self):
        from docx.oxml import parse_xml
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        for wrapper in ('ins', 'moveFrom', 'moveTo', 'fldSimple'):
            with self.subTest(wrapper=wrapper):
                doc = Document(self.source)
                p = doc.paragraphs[0]; p.clear()
                p._p.append(parse_xml(f'<w:{wrapper} xmlns:w="{ns}" w:id="1"><w:r><w:t>Giữ</w:t></w:r></w:{wrapper}>'))
                source = self.base / 'revision-source.docx'; doc.save(source)
                output = self.base / 'revision-output.docx'
                with self.assertRaisesRegex(ValueError, 'field|revision'):
                    word.edit(source, output, {'schema_version': 1, 'operations': [
                        {'op': 'replace_text', 'find': 'Giữ', 'replace': 'Đổi'}]})
                self.assertFalse(output.exists())
        doc = Document(self.source)
        for p in doc.paragraphs[:3]: p.clear()
        doc.paragraphs[0]._p.append(parse_xml(f'<w:r xmlns:w="{ns}"><w:fldChar w:fldCharType="begin"/><w:instrText> TOC </w:instrText><w:fldChar w:fldCharType="separate"/></w:r>'))
        doc.paragraphs[1].add_run('Giữ')
        doc.paragraphs[2]._p.append(parse_xml(f'<w:r xmlns:w="{ns}"><w:fldChar w:fldCharType="end"/></w:r>'))
        source = self.base / 'field-spanning.docx'; doc.save(source)
        for op in ({'op': 'replace_text', 'find': 'Giữ', 'replace': 'Đổi'},
                   {'op': 'set_text', 'text': 'Đổi'},
                   {'op': 'format_run', 'run': 1, 'text': 'Đổi', 'format': {'bold': True}},
                   {'op': 'delete_run', 'run': 1}):
            with self.subTest(op=op['op']), self.assertRaisesRegex(ValueError, 'field|revision'):
                word.edit(source, self.base / 'field-spanning-output.docx', {'schema_version': 1,
                          'operations': [{**op, 'target': {'paragraph': 2}}]})

    def test_global_replace_excludes_text_boxes(self):
        from docx.oxml import parse_xml
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        doc = Document(self.source)
        p = doc.paragraphs[0]; p.clear(); p.add_run('Giữ')
        p._p.append(parse_xml(f'<w:r xmlns:w="{ns}"><w:pict><w:txbxContent><w:p><w:r><w:t>Giữ</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>'))
        source = self.base / 'textbox-source.docx'; doc.save(source)
        _, output = self.run_edit([{'op': 'replace_text', 'find': 'Giữ', 'replace': 'Đổi', 'expected_count': 1}], source=source)
        result = Document(output)
        self.assertEqual(result.paragraphs[0].text, 'Đổi')
        self.assertEqual(result.paragraphs[0]._p.xpath('.//w:txbxContent//w:t')[0].text, 'Giữ')

    def test_block_edits_refuse_partial_bookmark_ranges(self):
        from docx.oxml import parse_xml
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        doc = Document(self.source)
        doc.paragraphs[0]._p.insert(0, parse_xml(f'<w:bookmarkStart xmlns:w="{ns}" w:id="3" w:name="Across"/>'))
        doc.paragraphs[1]._p.append(parse_xml(f'<w:bookmarkEnd xmlns:w="{ns}" w:id="3"/>'))
        source = self.base / 'range-source.docx'; doc.save(source)
        for kind in ('clone_block', 'move_block', 'delete_block'):
            op = {'op': kind, 'block': 1}
            if kind != 'delete_block': op['before'] = 4
            with self.subTest(op=kind), self.assertRaisesRegex(ValueError, 'range|bookmark'):
                word.edit(source, self.base / 'range-result.docx', {'schema_version': 1, 'operations': [op]})

    def test_clone_uses_bookmark_names_from_all_parts(self):
        from docx.oxml import parse_xml
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        doc = Document(self.source)
        for p, ident, name in ((doc.paragraphs[0], 3, 'Mark'), (doc.sections[0].header.paragraphs[0], 4, 'clone_4')):
            p._p.insert(0, parse_xml(f'<w:bookmarkStart xmlns:w="{ns}" w:id="{ident}" w:name="{name}"/>'))
            p._p.append(parse_xml(f'<w:bookmarkEnd xmlns:w="{ns}" w:id="{ident}"/>'))
        source = self.base / 'clone-name-source.docx'; doc.save(source)
        result, _ = self.run_edit([{'op': 'clone_block', 'block': 1, 'before': 2}], source=source)
        names = [x.get('{'+ns+'}name').casefold() for root in (result.element, result.sections[0].header._element)
                 for x in root.xpath('.//w:bookmarkStart')]
        self.assertEqual(len(names), len(set(names)))

    def test_text_edit_refuses_page_and_column_break_runs(self):
        from docx.oxml import parse_xml
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        for kind in ('page', 'column'):
            doc = Document(self.source); p = doc.paragraphs[0]; p.clear()
            p._p.append(parse_xml(f'<w:r xmlns:w="{ns}"><w:t>A</w:t><w:br w:type="{kind}"/></w:r>'))
            source = self.base / 'layout-break.docx'; doc.save(source)
            for op in ({'op': 'set_text', 'text': 'Mới'}, {'op': 'replace_text', 'find': 'A', 'replace': 'B'}):
                output = self.base / 'layout-break-result.docx'; output.unlink(missing_ok=True)
                with self.subTest(kind=kind, op=op['op']), self.assertRaises(ValueError):
                    word.edit(source, output, {'schema_version': 1, 'operations': [{**op, 'target': {'paragraph': 1}}]})
                self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
