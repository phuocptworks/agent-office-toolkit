"""Ca kiểm thử PPTX: thứ tự slide, quan hệ clone, dữ liệu chart và notes."""

from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile
from io import BytesIO

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
try:
    import lxml, docx, pptx, PIL, openpyxl  # noqa: F401
except ImportError as exc:
    raise unittest.SkipTest(
        "Editing dependencies absent; run .venv/bin/python -P -m unittest discover -s tests -v"
    ) from exc
from editing import slides
from pptx import Presentation
from PIL import Image
import openpyxl


class SlidesEditTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory(prefix="office-slides-tests-")
        cls.base = Path(cls.tmp.name)
        cls.source = cls.base / "input.pptx"
        subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "create",
                "--format",
                "pptx",
                "--input",
                str(ROOT / "examples/dashboard.pptx.json"),
                "--output",
                str(cls.source),
            ],
            check=True,
            capture_output=True,
        )
        cls.png = cls.base / "image.png"
        Image.new("RGB", (40, 30), "red").save(cls.png)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def run_edit(self, ops, checks=(), source=None):
        output = self.base / (self._testMethodName + ".pptx")
        spec = {"schema_version": 1, "operations": ops, "checks": list(checks)}
        src = source or self.source
        slides.edit(src, output, spec)
        self.assertTrue(slides.verify(src, output, spec)["valid"])
        return Presentation(output), output

    def test_slide_clone_chart_data_notes_independent(self):
        prs, out = self.run_edit(
            [
                {"op": "clone_slide", "slide": 1, "before": 3},
                {
                    "op": "chart_data",
                    "slide": 3,
                    "shape": 3,
                    "data": {"categories": ["A", "B", "C"], "series": [{"name": "QA", "values": [1, 2, 3]}]},
                },
                {"op": "set_notes", "slide": 3, "text": "Ghi chú riêng"},
                {"op": "move_slide", "slide": 3, "before": 2},
                {"op": "delete_slide", "slide": 3},
            ],
            [
                {"kind": "slide_count", "count": 2},
                {"kind": "chart_values", "slide": 1, "shape": 3, "values": [62, 78, 91]},
                {"kind": "chart_values", "slide": 2, "shape": 3, "values": [1, 2, 3]},
                {"kind": "notes", "slide": 2, "text": "Ghi chú riêng"},
            ],
        )
        self.assertNotEqual(
            prs.slides[0].shapes[2].chart.part.partname, prs.slides[1].shapes[2].chart.part.partname
        )
        self.assertNotEqual(
            prs.slides[0].notes_slide.notes_text_frame.text, prs.slides[1].notes_slide.notes_text_frame.text
        )
        with ZipFile(out) as z:
            books = [
                openpyxl.load_workbook(BytesIO(z.read(n)), data_only=False)
                for n in z.namelist()
                if "/embeddings/" in n and n.endswith(".xlsx")
            ]
            self.assertEqual(len(books), 2)
            self.assertEqual(sorted(b.active["B2"].value for b in books), [1, 62])

    def test_cross_runs_placeholders_and_formatting(self):
        source = self.base / "runs.pptx"
        p = Presentation(self.source)
        tf = p.slides[0].shapes[1].text_frame
        tf.clear()
        a = tf.paragraphs[0].add_run()
        a.text = "A {{na"
        a.font.bold = True
        b = tf.paragraphs[0].add_run()
        b.text = "me}} Z"
        b.font.italic = True
        p.save(source)
        prs, out = self.run_edit(
            [{"op": "replace_placeholders", "values": {"name": "Việt Nam"}, "expected_count": 1}],
            source=source,
        )
        para = prs.slides[0].shapes[1].text_frame.paragraphs[0]
        self.assertEqual(para.text, "A Việt Nam Z")
        self.assertTrue(para.runs[0].font.bold)
        self.assertTrue(para.runs[1].font.italic)

    def test_insert_delete_slide_preserves_layout(self):
        prs, out = self.run_edit(
            [
                {"op": "insert_slide", "before": 2, "layout": 1},
                {"op": "add_text", "slide": 2, "x": 1, "y": 1, "width": 4, "height": 1, "text": "QA"},
                {"op": "move_slide", "slide": 2, "before": 4},
                {"op": "delete_slide", "slide": 3},
            ],
            [{"kind": "slide_count", "count": 2}],
        )
        self.assertIn("Kế hoạch", prs.slides[1].shapes[0].text)

    def test_text_paragraph_run_operations(self):
        prs, out = self.run_edit(
            [
                {"op": "set_text", "slide": 1, "shape": 2, "text": "QA"},
                {
                    "op": "insert_paragraph",
                    "slide": 1,
                    "shape": 2,
                    "paragraph": 2,
                    "text": "Đoạn mới",
                    "format": {"font": {"size_pt": 14, "color": "FF0000"}},
                },
                {
                    "op": "insert_run",
                    "slide": 1,
                    "shape": 2,
                    "paragraph": 2,
                    "run": 1,
                    "text": "A ",
                    "format": {"bold": True},
                },
                {
                    "op": "format_text",
                    "slide": 1,
                    "shape": 2,
                    "paragraph": 2,
                    "run": 1,
                    "format": {"italic": True},
                },
                {"op": "delete_run", "slide": 1, "shape": 2, "paragraph": 2, "run": 2},
                {"op": "delete_paragraph", "slide": 1, "shape": 2, "paragraph": 1},
            ]
        )
        self.assertEqual(prs.slides[0].shapes[1].text, "A ")

    def test_objects_geometry_align_clone(self):
        prs, out = self.run_edit(
            [
                {
                    "op": "add_shape",
                    "slide": 2,
                    "type": "rectangle",
                    "x": 1,
                    "y": 1,
                    "width": 2,
                    "height": 1,
                    "format": {"fill": "FF0000"},
                },
                {"op": "clone_object", "slide": 2, "shape": 2},
                {"op": "move_object", "slide": 2, "shape": 3, "x": 5, "y": 3},
                {"op": "resize_object", "slide": 2, "shape": 3, "width": 3, "height": 2},
                {"op": "align_objects", "slide": 2, "shapes": [2, 3], "alignment": "top"},
                {"op": "delete_object", "slide": 2, "shape": 1},
            ]
        )
        self.assertEqual(len(prs.slides[1].shapes), 2)
        self.assertEqual(prs.slides[1].shapes[0].top, prs.slides[1].shapes[1].top)

    def test_clone_chart_object_independent(self):
        prs, out = self.run_edit(
            [
                {"op": "clone_object", "slide": 1, "shape": 3},
                {
                    "op": "chart_data",
                    "slide": 1,
                    "shape": 7,
                    "data": {"categories": ["A"], "series": [{"name": "QA", "values": [12]}]},
                },
            ]
        )
        self.assertEqual(list(prs.slides[0].shapes[2].chart.series[0].values), [62, 78, 91])
        self.assertEqual(list(prs.slides[0].shapes[6].chart.series[0].values), [12])

    def test_table_rows_columns_merge_format(self):
        prs, out = self.run_edit(
            [
                {"op": "insert_row", "slide": 1, "shape": 4, "row": 2, "values": ["A", "B"]},
                {
                    "op": "insert_column",
                    "slide": 1,
                    "shape": 4,
                    "col": 2,
                    "width": 1,
                    "values": ["1", "2", "3", "4", "5"],
                },
                {"op": "delete_row", "slide": 1, "shape": 4, "row": 5},
                {"op": "delete_column", "slide": 1, "shape": 4, "col": 3},
                {
                    "op": "set_cell",
                    "slide": 1,
                    "shape": 4,
                    "row": 2,
                    "col": 2,
                    "text": "QA",
                    "format": {"fill": "FF0000", "font": {"bold": True}},
                },
                {"op": "merge_cells", "slide": 1, "shape": 4, "row": 1, "col": 1, "end_row": 1, "end_col": 2},
                {"op": "split_cell", "slide": 1, "shape": 4, "row": 1, "col": 1},
            ]
        )
        table = prs.slides[0].shapes[3].table
        self.assertEqual(len(table.rows), 4)
        self.assertEqual(len(table.columns), 2)
        self.assertEqual(table.cell(1, 1).text, "QA")

    def test_picture_add_replace_crop_resize_delete(self):
        prs, out = self.run_edit(
            [
                {
                    "op": "add_picture",
                    "slide": 2,
                    "path": str(self.png),
                    "x": 1,
                    "y": 1,
                    "width": 2,
                    "height": 1,
                },
                {"op": "replace_picture", "slide": 2, "shape": 2, "path": str(self.png)},
                {"op": "crop_picture", "slide": 2, "shape": 2, "left": 0.1, "right": 0.2},
                {"op": "format_picture", "slide": 2, "shape": 2, "width": 3, "height": 2},
            ]
        )
        pic = prs.slides[1].shapes[1]
        self.assertAlmostEqual(pic.crop_left, 0.1)
        self.assertEqual(pic.image.size, (40, 30))

    def test_add_chart_xy_bubble_and_format(self):
        ops = [
            {
                "op": "add_chart",
                "slide": 2,
                "x": 1,
                "y": 1,
                "width": 4,
                "height": 3,
                "type": "xy_scatter",
                "data": {
                    "kind": "xy",
                    "series": [{"name": "XY", "points": [{"x": 1, "y": 2}, {"x": 2, "y": 4}]}],
                },
            },
            {
                "op": "add_chart",
                "slide": 2,
                "x": 5,
                "y": 1,
                "width": 4,
                "height": 3,
                "type": "bubble",
                "data": {
                    "kind": "bubble",
                    "series": [{"name": "B", "points": [{"x": 1, "y": 2, "size": 3}]}],
                },
            },
            {
                "op": "format_chart",
                "slide": 2,
                "shape": 2,
                "title": "QA",
                "legend": True,
                "legend_position": "bottom",
                "series": [{"index": 1, "fill": "00FF00"}],
            },
        ]
        prs, out = self.run_edit(ops)
        self.assertEqual(prs.slides[1].shapes[1].chart.chart_title.text_frame.text, "QA")

    def test_clone_preserves_notes_and_internal_links(self):
        source = self.base / "linked.pptx"
        prs = Presentation(self.source)
        prs.slides[0].shapes[1].click_action.target_slide = prs.slides[1]
        original_notes = prs.slides[0].notes_slide.notes_text_frame.text
        prs.save(source)
        prs, out = self.run_edit([{"op": "clone_slide", "slide": 1, "before": 3}], source=source)
        self.assertEqual(prs.slides[2].notes_slide.notes_text_frame.text, original_notes)
        self.assertEqual(prs.slides[2].shapes[1].click_action.target_slide.slide_id, prs.slides[1].slide_id)
        self.assertIsNot(prs.slides[0].notes_slide.part, prs.slides[2].notes_slide.part)
        with self.assertRaisesRegex(ValueError, "incoming"):
            slides.edit(
                out,
                self.base / "bad-delete-link.pptx",
                {"schema_version": 1, "operations": [{"op": "delete_slide", "slide": 2}]},
            )

    def test_replacement_does_not_cross_soft_break(self):
        source = self.base / "break.pptx"
        prs = Presentation(self.source)
        prs.slides[0].shapes[1].text_frame.paragraphs[0].text = "ab\vcd"
        prs.save(source)
        with self.assertRaisesRegex(ValueError, "No replacement matched"):
            slides.edit(
                source,
                self.base / "bad-break.pptx",
                {
                    "schema_version": 1,
                    "operations": [
                        {"op": "replace_text", "slide": 1, "shape": 2, "find": "abcd", "replace": "x"}
                    ],
                },
            )
        prs, out = self.run_edit(
            [{"op": "replace_text", "slide": 1, "shape": 2, "find": "cd", "replace": "EF"}], source=source
        )
        self.assertEqual(prs.slides[0].shapes[1].text, "ab\vEF")

    def test_negative_operations_and_checks(self):
        cases = [
            [],
            [{"op": "missing"}],
            [{"op": "delete_slide", "slide": 0}],
            [{"op": "set_text", "slide": 1, "shape": 2, "text": "a\nb"}],
            [{"op": "crop_picture", "slide": 1, "shape": 5, "left": 0.8, "right": 0.8}],
            [
                {
                    "op": "chart_data",
                    "slide": 1,
                    "shape": 3,
                    "data": {"categories": ["A"], "series": [{"name": "QA", "values": [1, 2]}]},
                }
            ],
            [{"op": "add_shape", "slide": 2, "type": "INVALID", "x": 1, "y": 1, "width": 2, "height": 1}],
        ]
        for i, ops in enumerate(cases):
            target = self.base / f"bad-{i}.pptx"
            with self.subTest(i=i), self.assertRaises(ValueError):
                slides.edit(self.source, target, {"schema_version": 1, "operations": ops})
            self.assertFalse(target.exists())
        with self.assertRaises(ValueError):
            slides.verify(None, self.source, {"checks": [{"kind": "slide_count", "count": 9}]})

    def test_set_cell_refuses_fields_in_later_paragraphs(self):
        from pptx.util import Inches
        from pptx.oxml.xmlchemy import OxmlElement
        source = self.base / 'field-cell.pptx'
        prs = Presentation(self.source)
        slide = prs.slides[0]
        shape = slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(2), Inches(1))
        tf = shape.table.cell(0, 0).text_frame
        tf.paragraphs[0].text = 'Giữ nguyên'
        field = OxmlElement('a:fld')
        field.set('id', '{00000000-0000-0000-0000-000000000001}')
        field.set('type', 'slidenum')
        text = OxmlElement('a:t'); text.text = '1'; field.append(text)
        tf.add_paragraph()._p.append(field)
        prs.save(source)
        target = self.base / 'field-cell-result.pptx'
        with self.assertRaisesRegex(ValueError, '[Ff]ield'):
            slides.edit(source, target, {'schema_version': 1, 'operations': [
                {'op': 'set_cell', 'slide': 1, 'shape': len(slide.shapes), 'row': 1, 'col': 1, 'text': 'Mới'}]})
        self.assertFalse(target.exists())


if __name__ == "__main__":
    unittest.main()
