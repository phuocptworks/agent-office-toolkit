"""Chỉnh sửa PPTX có kiểm soát; clone part riêng cho chart, dữ liệu và notes."""

from copy import deepcopy
from pathlib import Path
import re
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData, BubbleChartData
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from .doc_common import (
    keys,
    integer,
    number,
    boolean,
    string,
    choice,
    item,
    color,
    operations,
    archive_verify,
    preserved_parts,
    check_equal,
    package_state,
    preserve_package,
)

ALIGN = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
}
FONT_KEYS = {"name", "size_pt", "bold", "italic", "underline", "color"}


def _font(font, spec):
    keys(spec, FONT_KEYS)
    for key, value in spec.items():
        if key == "name":
            font.name = string(value, True)
        elif key == "size_pt":
            font.size = Pt(number(value, 1, 4000))
        elif key == "color":
            font.color.rgb = RGBColor.from_string(color(value))
        else:
            setattr(font, key, boolean(value))


def _shape(prs, op):
    return item(item(prs.slides, op["slide"]).shapes, op["shape"])


def _paragraph(shape, index):
    if not shape.has_text_frame:
        raise ValueError("Shape has no text frame")
    return item(shape.text_frame.paragraphs, index)


def _format_paragraph(paragraph, spec):
    keys(spec, {"align", "level", "font", "space_before_pt", "space_after_pt", "line_spacing"})
    if "align" in spec:
        paragraph.alignment = choice(spec["align"], ALIGN)
    if "level" in spec:
        paragraph.level = integer(spec["level"], 0, 8)
    if "font" in spec:
        _font(paragraph.font, spec["font"])
        for run in paragraph.runs:
            _font(run.font, spec["font"])
    for key in ("space_before_pt", "space_after_pt"):
        if key in spec:
            setattr(paragraph, key[:-3], Pt(number(spec[key], 0, 1584)))
    if "line_spacing" in spec:
        paragraph.line_spacing = number(spec["line_spacing"], 0.1, 20)


def _replace(paragraph, old, new):
    if paragraph._p.xpath("./a:fld"):
        raise ValueError("Text replacement in paragraphs with fields is unsafe")
    full = paragraph.text
    if old not in full:
        return 0
    runs = list(paragraph.runs)
    positions = []
    pos = 0
    while True:
        pos = full.find(old, pos)
        if pos < 0:
            break
        positions.append(pos)
        pos += len(old)
    starts = []
    offset = 0
    run_index = 0
    for el in paragraph._p:
        if el.tag == qn("a:r"):
            starts.append(offset)
            offset += len(runs[run_index].text)
            run_index += 1
        elif el.tag == qn("a:br"):
            offset += 1
    for start in reversed(positions):
        end = start + len(old)
        first = next(i for i, r in enumerate(runs) if starts[i] + len(r.text) > start)
        last = next(i for i, r in enumerate(runs) if starts[i] + len(r.text) >= end)
        left = runs[first].text[: start - starts[first]]
        right = runs[last].text[end - starts[last] :]
        if first == last:
            runs[first].text = left + new + right
        else:
            runs[first].text = left + new
            for i in range(first + 1, last):
                runs[i].text = ""
            runs[last].text = right
    return len(positions)


def _set_paragraph(paragraph, text):
    if paragraph._p.xpath("./a:fld"):
        raise ValueError("Cannot replace a field paragraph")
    runs = list(paragraph.runs)
    if runs:
        runs[0].text = string(text)
        for run in runs[1:]:
            run.text = ""
        for br in paragraph._p.xpath("./a:br"):
            paragraph._p.remove(br)
    else:
        paragraph.add_run().text = string(text)


def _textframes(shape):
    if shape.has_text_frame:
        yield shape.text_frame
    if shape.has_table:
        seen = set()
        for row in shape.table.rows:
            for cell in row.cells:
                if id(cell._tc) not in seen:
                    seen.add(id(cell._tc))
                    yield cell.text_frame
    if shape.shape_type == 6:
        for child in shape.shapes:
            yield from _textframes(child)


def _unique_partname(part, occupied):
    name = str(part.partname)
    match = re.match(r"^(.*?)(\d+)(\.[^/]+)$", name)
    stem = match.group(1) if match else name.rsplit(".", 1)[0]
    suffix = match.group(3) if match else "." + name.rsplit(".", 1)[-1]
    i = 1
    while f"{stem}{i}{suffix}" in occupied:
        i += 1
    result = f"{stem}{i}{suffix}"
    occupied.add(result)
    return PackURI(result)


def _clone_part(part, package, mapping, occupied):
    if part in mapping:
        return mapping[part]
    cloned = type(part).load(_unique_partname(part, occupied), part.content_type, package, part.blob)
    mapping[part] = cloned
    changes = {}
    # Các part diện mạo chia sẻ nguyên trạng; dữ liệu/chart/notes cần bản riêng.
    shared = {RT.SLIDE_LAYOUT, RT.SLIDE_MASTER, RT.NOTES_MASTER, RT.THEME, RT.IMAGE, RT.HYPERLINK}
    for rel in part.rels.values():
        if rel.is_external:
            rid = cloned.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            if rel.reltype == RT.SLIDE and rel.target_part not in mapping:
                target = rel.target_part
            elif rel.reltype in shared:
                target = rel.target_part
            else:
                target = _clone_part(rel.target_part, package, mapping, occupied)
            rid = cloned.relate_to(target, rel.reltype)
        changes[rel.rId] = rid
    if hasattr(cloned, "_element"):
        ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        for el in cloned._element.iter():
            for key, value in list(el.attrib.items()):
                if key.startswith("{" + ns + "}") and value in changes:
                    el.set(key, changes[value])
    return cloned


def _clone_slide(prs, index, before):
    slide = item(prs.slides, index)
    package = prs.part.package
    occupied = {str(p.partname) for p in package.iter_parts()}
    clone = _clone_part(slide.part, package, {}, occupied)
    rid = prs.part.relate_to(clone, RT.SLIDE)
    sid = prs.slides._sldIdLst.add_sldId(rid)
    target = integer(before, 1, len(prs.slides))
    prs.slides._sldIdLst.remove(sid)
    prs.slides._sldIdLst.insert(target - 1, sid)


def _geometry(shape, op):
    for field, prop in [("x", "left"), ("y", "top"), ("width", "width"), ("height", "height")]:
        if field in op:
            setattr(
                shape, prop, Inches(number(op[field], 0.001 if field in {"width", "height"} else -100, 100))
            )
    if "rotation" in op:
        shape.rotation = number(op["rotation"], -36000, 36000)


def _fill_line(shape, spec):
    keys(spec, {"fill", "line_color", "line_width_pt", "rotation"})
    if "fill" in spec:
        if spec["fill"] is None:
            shape.fill.background()
        else:
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor.from_string(color(spec["fill"]))
    if "line_color" in spec:
        if spec["line_color"] is None:
            shape.line.fill.background()
        else:
            shape.line.color.rgb = RGBColor.from_string(color(spec["line_color"]))
    if "line_width_pt" in spec:
        shape.line.width = Pt(number(spec["line_width_pt"], 0, 100))
    if "rotation" in spec:
        shape.rotation = number(spec["rotation"], -36000, 36000)


def _chart_data(spec, chart=None):
    keys(spec, {"kind", "categories", "series"}, {"series"})
    kind = choice(spec.get("kind", "category"), {"category", "xy", "bubble"})
    if not isinstance(spec["series"], list) or not spec["series"]:
        raise ValueError("Chart series must be nonempty")
    if chart is not None:
        name = str(chart.chart_type)
        expected = "bubble" if "BUBBLE" in name else "xy" if "SCATTER" in name else "category"
        if kind != expected:
            raise ValueError(f"Chart data kind must be {expected}")
        if len(chart.plots) != 1:
            raise ValueError("Replacing data in combination charts is unsupported")
    data = {"category": CategoryChartData, "xy": XyChartData, "bubble": BubbleChartData}[kind]()
    if kind == "category":
        categories = spec.get("categories")
        if not isinstance(categories, list) or not categories:
            raise ValueError("categories must be nonempty")
        if any(isinstance(c, (list, dict, bool)) or c is None for c in categories):
            raise ValueError("Only flat string/numeric categories supported")
        data.categories = [string(c) if isinstance(c, str) else number(c, -1e100, 1e100) for c in categories]
    elif "categories" in spec:
        raise ValueError("categories only supported for category charts")
    for series in spec["series"]:
        if kind == "category":
            keys(series, {"name", "values"}, {"name", "values"})
            values = series["values"]
            if not isinstance(values, list) or len(values) != len(spec["categories"]):
                raise ValueError("Chart values must match categories")
            data.add_series(
                string(series["name"]), [None if v is None else number(v, -1e100, 1e100) for v in values]
            )
        else:
            keys(series, {"name", "points"}, {"name", "points"})
            if not isinstance(series["points"], list) or not series["points"]:
                raise ValueError("Chart points must be nonempty")
            target = data.add_series(string(series["name"]))
            for point in series["points"]:
                fields = {"x", "y", "size"} if kind == "bubble" else {"x", "y"}
                keys(point, fields, fields)
                args = [number(point["x"], -1e100, 1e100), number(point["y"], -1e100, 1e100)]
                if kind == "bubble":
                    args.append(number(point["size"], 0, 1e100))
                target.add_data_point(*args)
    return data


def _table(shape):
    if not shape.has_table:
        raise ValueError("Shape is not a table")
    return shape.table


def _plain_table(table):
    if any(cell.is_merge_origin or cell.is_spanned for row in table.rows for cell in row.cells):
        raise ValueError("Row/column mutation on merged tables is unsupported")


def _apply(prs, op):
    name = op.get("op")
    if name in {"insert_slide", "delete_slide", "move_slide", "clone_slide"}:
        fields = {
            "insert_slide": {"before", "layout"},
            "delete_slide": {"slide"},
            "move_slide": {"slide", "before"},
            "clone_slide": {"slide", "before"},
        }[name]
        keys(op, fields | {"op"}, ({"before"} if name == "insert_slide" else fields) | {"op"})
        if name == "insert_slide":
            before = integer(op["before"], 1, len(prs.slides) + 1)
            layout = item(prs.slide_layouts, op.get("layout", 1))
            prs.slides.add_slide(layout)
            sid = prs.slides._sldIdLst[-1]
            prs.slides._sldIdLst.remove(sid)
            prs.slides._sldIdLst.insert(before - 1, sid)
        elif name == "clone_slide":
            _clone_slide(prs, op["slide"], op["before"])
        else:
            idx = integer(op["slide"], 1, len(prs.slides))
            sid = prs.slides._sldIdLst[idx - 1]
            if name == "delete_slide":
                if len(prs.slides) == 1:
                    raise ValueError("Cannot delete final slide")
                # Internal links pointing at a deleted slide cannot be silently discarded.
                doomed = prs.slides[idx - 1].part
                own_notes = {
                    r.target_part
                    for r in doomed.rels.values()
                    if not r.is_external and r.reltype == RT.NOTES_SLIDE
                }
                for part in prs.part.package.iter_parts():
                    if part in {prs.part, doomed} | own_notes:
                        continue
                    if any(not r.is_external and r.target_part is doomed for r in part.rels.values()):
                        raise ValueError("Slide has incoming internal links")
                prs.part.drop_rel(sid.rId)
                prs.slides._sldIdLst.remove(sid)
            else:
                before = integer(op["before"], 1, len(prs.slides) + 1)
                prs.slides._sldIdLst.remove(sid)
                prs.slides._sldIdLst.insert(before - 2 if before > idx else before - 1, sid)
    elif name in {"replace_text", "replace_placeholders"}:
        fields = (
            {"find", "replace", "slide", "shape", "expected_count"}
            if name == "replace_text"
            else {"values", "slide", "shape", "expected_count"}
        )
        keys(op, fields | {"op"}, {"op"} | ({"find", "replace"} if name == "replace_text" else {"values"}))
        if name == "replace_text":
            replacements = {string(op["find"], True): string(op["replace"])}
        else:
            if not isinstance(op["values"], dict) or not op["values"]:
                raise ValueError("values must be nonempty")
            replacements = {"{{" + string(k, True) + "}}": string(v) for k, v in op["values"].items()}
        if "shape" in op and "slide" not in op:
            raise ValueError("shape requires slide")
        slides = [item(prs.slides, op["slide"])] if "slide" in op else list(prs.slides)
        shapes = [_shape(prs, op)] if "shape" in op else [s for slide in slides for s in slide.shapes]
        count = sum(
            _replace(p, old, new)
            for old, new in replacements.items()
            for shape in shapes
            for tf in _textframes(shape)
            for p in tf.paragraphs
        )
        if "expected_count" in op:
            check_equal(count, integer(op["expected_count"], 0), "replacement count")
        if not count:
            raise ValueError("No replacement matched")
        return {"replacements": count}
    elif name in {
        "set_text",
        "format_text",
        "insert_paragraph",
        "delete_paragraph",
        "insert_run",
        "delete_run",
    }:
        fields = {
            "set_text": {"slide", "shape", "paragraph", "run", "text", "format"},
            "format_text": {"slide", "shape", "paragraph", "run", "format"},
            "insert_paragraph": {"slide", "shape", "paragraph", "text", "format"},
            "delete_paragraph": {"slide", "shape", "paragraph"},
            "insert_run": {"slide", "shape", "paragraph", "run", "text", "format"},
            "delete_run": {"slide", "shape", "paragraph", "run"},
        }[name]
        required = (
            {"op", "slide", "shape"}
            | ({"text"} if name in {"set_text", "insert_paragraph", "insert_run"} else set())
            | ({"format"} if name == "format_text" else set())
            | (
                {"paragraph"}
                if name in {"insert_paragraph", "delete_paragraph", "insert_run", "delete_run"}
                else set()
            )
            | ({"run"} if name in {"insert_run", "delete_run"} else set())
        )
        keys(op, fields | {"op"}, required)
        if name == "format_text" and not op["format"]:
            raise ValueError("format must be nonempty")
        shape = _shape(prs, op)
        if not shape.has_text_frame:
            raise ValueError("Shape has no text frame")
        tf = shape.text_frame
        if "run" in op and "paragraph" not in op:
            raise ValueError("run requires paragraph")
        if name == "insert_paragraph":
            index = integer(op["paragraph"], 1, len(tf.paragraphs) + 1)
            existing = list(tf.paragraphs)
            p = tf.add_paragraph()
            p.text = string(op["text"])
            if index <= len(existing):
                existing[index - 1]._p.addprevious(p._p)
            if "format" in op:
                _format_paragraph(p, op["format"])
        elif name == "delete_paragraph":
            if len(tf.paragraphs) == 1:
                raise ValueError("Cannot delete final paragraph")
            p = _paragraph(shape, op["paragraph"])
            p._p.getparent().remove(p._p)
        elif name in {"insert_run", "delete_run"}:
            p = _paragraph(shape, op["paragraph"])
            runs = list(p.runs)
            if name == "delete_run":
                r = item(runs, op["run"])
                r._r.getparent().remove(r._r)
            else:
                index = integer(op["run"], 1, len(runs) + 1)
                r = p.add_run()
                r.text = string(op["text"])
                if index <= len(runs):
                    runs[index - 1]._r.addprevious(r._r)
                if "format" in op:
                    _font(r.font, op["format"])
        elif "run" in op:
            run = item(_paragraph(shape, op["paragraph"]).runs, op["run"])
            if name == "set_text":
                run.text = string(op["text"])
            if "format" in op:
                _font(run.font, op["format"])
        else:
            paragraphs = [_paragraph(shape, op["paragraph"])] if "paragraph" in op else list(tf.paragraphs)
            if name == "set_text":
                if "paragraph" in op:
                    _set_paragraph(paragraphs[0], op["text"])
                else:
                    lines = string(op["text"]).split("\n")
                    if len(lines) != len(paragraphs):
                        raise ValueError(
                            "Shape-level set_text must preserve paragraph count; use insert/delete_paragraph"
                        )
                    for p, text in zip(paragraphs, lines):
                        _set_paragraph(p, text)
            if "format" in op:
                for p in paragraphs:
                    _format_paragraph(p, op["format"])
    elif name in {"add_text", "add_shape", "add_picture", "add_table", "add_chart"}:
        fields = {
            "add_text": {"text", "format"},
            "add_shape": {"type", "format"},
            "add_picture": {"path"},
            "add_table": {"rows"},
            "add_chart": {"type", "data"},
        }[name] | {"slide", "x", "y", "width", "height", "rotation", "name"}
        required = {"op", "slide", "x", "y", "width", "height"} | {
            "add_text": {"text"},
            "add_shape": {"type"},
            "add_picture": {"path"},
            "add_table": {"rows"},
            "add_chart": {"type", "data"},
        }[name]
        keys(op, fields | {"op"}, required)
        slide = item(prs.slides, op["slide"])
        geometry = [
            Inches(number(op[k], 0.001 if k in {"width", "height"} else -100, 100))
            for k in ("x", "y", "width", "height")
        ]
        if name == "add_text":
            shape = slide.shapes.add_textbox(*geometry)
            shape.text = string(op["text"])
            if "format" in op:
                for p in shape.text_frame.paragraphs:
                    _format_paragraph(p, op["format"])
        elif name == "add_shape":
            kind = string(op["type"], True).upper()
            if not hasattr(MSO_SHAPE, kind):
                raise ValueError("Unknown shape type")
            shape = slide.shapes.add_shape(getattr(MSO_SHAPE, kind), *geometry)
            if "format" in op:
                _fill_line(shape, op["format"])
        elif name == "add_picture":
            shape = slide.shapes.add_picture(string(op["path"], True), *geometry)
        elif name == "add_table":
            rows = op["rows"]
            if (
                not isinstance(rows, list)
                or not rows
                or not isinstance(rows[0], list)
                or not rows[0]
                or any(not isinstance(row, list) or len(row) != len(rows[0]) for row in rows)
            ):
                raise ValueError("rows must be nonempty rectangular array")
            shape = slide.shapes.add_table(len(rows), len(rows[0]), *geometry)
            for row, values in zip(shape.table.rows, rows):
                for cell, value in zip(row.cells, values):
                    cell.text = string(value)
        else:
            kind = string(op["type"], True).upper()
            if not hasattr(XL_CHART_TYPE, kind):
                raise ValueError("Unknown chart type")
            shape = slide.shapes.add_chart(getattr(XL_CHART_TYPE, kind), *geometry, _chart_data(op["data"]))
        if "name" in op:
            shape.name = string(op["name"], True)
        if "rotation" in op:
            shape.rotation = number(op["rotation"], -36000, 36000)
    elif name in {"delete_object", "move_object", "resize_object", "format_object", "clone_object"}:
        fields = {"slide", "shape"} | (
            {"format"}
            if name == "format_object"
            else {"before"}
            if name == "clone_object"
            else set()
            if name == "delete_object"
            else {"x", "y", "width", "height", "rotation"}
        )
        keys(
            op, fields | {"op"}, {"op", "slide", "shape"} | ({"format"} if name == "format_object" else set())
        )
        shape = _shape(prs, op)
        slide = item(prs.slides, op["slide"])
        if name == "delete_object":
            shape._element.getparent().remove(shape._element)
        elif name == "format_object":
            if not op["format"]:
                raise ValueError("format must be nonempty")
            _fill_line(shape, op["format"])
        elif name == "clone_object":
            clone = deepcopy(shape._element)
            ids = [s.shape_id for s in slide.shapes]
            next_id = max(ids, default=0) + 1
            for el in clone.xpath(".//p:cNvPr"):
                el.set("id", str(next_id))
                el.set("name", el.get("name", "Object") + " clone")
                next_id += 1
            changes = {}
            package = prs.part.package
            occupied = {str(p.partname) for p in package.iter_parts()}
            ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            for el in clone.iter():
                for key, value in list(el.attrib.items()):
                    if not key.startswith("{" + ns + "}"):
                        continue
                    if value not in changes:
                        rel = slide.part.rels[value]
                        if rel.is_external:
                            rid = slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                        elif rel.reltype in {RT.CHART, RT.PACKAGE}:
                            rid = slide.part.relate_to(
                                _clone_part(rel.target_part, package, {}, occupied), rel.reltype
                            )
                        else:
                            rid = slide.part.relate_to(rel.target_part, rel.reltype)
                        changes[value] = rid
                    el.set(key, changes[value])
            before = integer(op.get("before", len(slide.shapes) + 1), 1, len(slide.shapes) + 1)
            if before <= len(slide.shapes):
                slide.shapes[before - 1]._element.addprevious(clone)
            else:
                slide.shapes._spTree.insert_element_before(clone, "p:extLst")
        else:
            if not any(k in op for k in ("x", "y", "width", "height", "rotation")):
                raise ValueError("No geometry provided")
            _geometry(shape, op)
    elif name == "align_objects":
        keys(
            op, {"op", "slide", "shapes", "alignment", "relative_to"}, {"op", "slide", "shapes", "alignment"}
        )
        if (
            not isinstance(op["shapes"], list)
            or len(op["shapes"]) < 2
            or len(set(op["shapes"])) != len(op["shapes"])
        ):
            raise ValueError("Need at least two distinct shape indices")
        slide = item(prs.slides, op["slide"])
        shapes = [item(slide.shapes, i) for i in op["shapes"]]
        alignment = choice(op["alignment"], {"left", "center", "right", "top", "middle", "bottom"})
        relative = choice(op.get("relative_to", "selection"), {"selection", "slide"})
        left = 0 if relative == "slide" else min(s.left for s in shapes)
        top = 0 if relative == "slide" else min(s.top for s in shapes)
        right = prs.slide_width if relative == "slide" else max(s.left + s.width for s in shapes)
        bottom = prs.slide_height if relative == "slide" else max(s.top + s.height for s in shapes)
        for s in shapes:
            if alignment in {"left", "center", "right"}:
                s.left = {"left": left, "center": (left + right - s.width) // 2, "right": right - s.width}[
                    alignment
                ]
            else:
                s.top = {"top": top, "middle": (top + bottom - s.height) // 2, "bottom": bottom - s.height}[
                    alignment
                ]
    elif name in {"replace_picture", "crop_picture", "format_picture"}:
        fields = {"slide", "shape"} | (
            {"path"}
            if name == "replace_picture"
            else {"left", "top", "right", "bottom"}
            if name == "crop_picture"
            else {"x", "y", "width", "height", "rotation"}
        )
        keys(
            op, fields | {"op"}, {"op", "slide", "shape"} | ({"path"} if name == "replace_picture" else set())
        )
        shape = _shape(prs, op)
        if shape.shape_type != 13:
            raise ValueError("Shape is not a picture")
        if name == "replace_picture":
            _, rid = shape.part.get_or_add_image_part(string(op["path"], True))
            blip = shape._element.blipFill.blip
            blip.rEmbed = rid
            blip.attrib.pop(qn("r:link"), None)
        elif name == "crop_picture":
            if not any(k in op for k in ("left", "top", "right", "bottom")):
                raise ValueError("No crop provided")
            values = {
                side: number(op.get(side, getattr(shape, "crop_" + side)), 0, 1)
                for side in ("left", "top", "right", "bottom")
            }
            if values["left"] + values["right"] >= 1 or values["top"] + values["bottom"] >= 1:
                raise ValueError("Crop removes complete image")
            for side, value in values.items():
                setattr(shape, "crop_" + side, value)
        else:
            if not any(k in op for k in ("x", "y", "width", "height", "rotation")):
                raise ValueError("No geometry provided")
            _geometry(shape, op)
    elif name in {
        "set_cell",
        "format_cell",
        "merge_cells",
        "split_cell",
        "insert_row",
        "delete_row",
        "insert_column",
        "delete_column",
    }:
        fields = {"slide", "shape", "row", "col"} | {
            "set_cell": {"text", "format"},
            "format_cell": {"format"},
            "merge_cells": {"end_row", "end_col"},
            "split_cell": set(),
            "insert_row": {"values", "height"},
            "delete_row": set(),
            "insert_column": {"values", "width"},
            "delete_column": set(),
        }[name]
        if name in {"insert_row", "delete_row"}:
            fields.discard("col")
        if name in {"insert_column", "delete_column"}:
            fields.discard("row")
        required = (
            {"op", "slide", "shape"}
            | ({"row"} if "row" in fields else set())
            | ({"col"} if "col" in fields else set())
            | (
                {"text"}
                if name == "set_cell"
                else {"format"}
                if name == "format_cell"
                else {"end_row", "end_col"}
                if name == "merge_cells"
                else set()
            )
        )
        keys(op, fields | {"op"}, required)
        shape = _shape(prs, op)
        table = _table(shape)
        if name in {"insert_row", "delete_row", "insert_column", "delete_column"}:
            _plain_table(table)
            if name == "insert_row":
                idx = integer(op["row"], 1, len(table.rows) + 1)
                el = deepcopy(table.rows[len(table.rows) - 1]._tr)
                el.set(
                    "h",
                    str(
                        int(
                            Inches(
                                number(
                                    op.get("height", table.rows[len(table.rows) - 1].height / 914400),
                                    0.01,
                                    100,
                                )
                            )
                        )
                    ),
                )
                if idx <= len(table.rows):
                    table.rows[idx - 1]._tr.addprevious(el)
                else:
                    table._tbl.append(el)
                cells = list(table.rows[idx - 1].cells)
                shape.height += int(el.get("h"))
            elif name == "delete_row":
                if len(table.rows) == 1:
                    raise ValueError("Cannot delete final table row")
                row = item(table.rows, op["row"])
                shape.height -= row.height
                table._tbl.remove(row._tr)
                return {}
            elif name == "insert_column":
                idx = integer(op["col"], 1, len(table.columns) + 1)
                width = Inches(
                    number(op.get("width", table.columns[len(table.columns) - 1].width / 914400), 0.01, 100)
                )
                grid = OxmlElement("a:gridCol")
                grid.set("w", str(int(width)))
                table._tbl.tblGrid.insert(idx - 1, grid)
                for row in table.rows:
                    row._tr.insert(idx - 1, deepcopy(row.cells[len(row.cells) - 1]._tc))
                cells = [row.cells[idx - 1] for row in table.rows]
                shape.width += width
            else:
                if len(table.columns) == 1:
                    raise ValueError("Cannot delete final table column")
                idx = integer(op["col"], 1, len(table.columns)) - 1
                width = table.columns[idx].width
                for row in table.rows:
                    row._tr.remove(row.cells[idx]._tc)
                table._tbl.tblGrid.remove(table._tbl.tblGrid[idx])
                shape.width -= width
                return {}
            values = op.get("values", [""] * len(cells))
            if not isinstance(values, list) or len(values) != len(cells):
                raise ValueError("values length mismatch")
            for cell, value in zip(cells, values):
                cell.text = string(value)
        else:
            cell = table.cell(
                integer(op["row"], 1, len(table.rows)) - 1, integer(op["col"], 1, len(table.columns)) - 1
            )
            if name == "merge_cells":
                er = integer(op["end_row"], op["row"], len(table.rows))
                ec = integer(op["end_col"], op["col"], len(table.columns))
                if er == op["row"] and ec == op["col"]:
                    raise ValueError("Merge requires at least two cells")
                cell.merge(table.cell(er - 1, ec - 1))
            elif name == "split_cell":
                cell.split()
            else:
                if name == "set_cell":
                    paragraphs = list(cell.text_frame.paragraphs)
                    if any(p._p.xpath('./a:fld') for p in paragraphs):
                        raise ValueError("Cannot replace a cell containing fields")
                    _set_paragraph(paragraphs[0], string(op["text"]))
                    for extra in paragraphs[1:]:
                        extra._p.getparent().remove(extra._p)
                if "format" in op:
                    spec = op["format"]
                    keys(
                        spec,
                        {
                            "fill",
                            "vertical",
                            "font",
                            "align",
                            "margin_left",
                            "margin_right",
                            "margin_top",
                            "margin_bottom",
                        },
                    )
                    if "fill" in spec:
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor.from_string(color(spec["fill"]))
                    if "vertical" in spec:
                        cell.vertical_anchor = choice(
                            spec["vertical"],
                            {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM},
                        )
                    for key in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
                        if key in spec:
                            setattr(cell, key, Inches(number(spec[key], 0, 10)))
                    for p in cell.text_frame.paragraphs:
                        _format_paragraph(p, {k: v for k, v in spec.items() if k in {"font", "align"}})
    elif name in {"chart_data", "format_chart"}:
        fields = (
            {"slide", "shape", "data"}
            if name == "chart_data"
            else {"slide", "shape", "title", "legend", "legend_position", "series"}
        )
        keys(op, fields | {"op"}, {"op", "slide", "shape"} | ({"data"} if name == "chart_data" else set()))
        shape = _shape(prs, op)
        if not shape.has_chart:
            raise ValueError("Shape is not a chart")
        chart = shape.chart
        if name == "chart_data":
            chart.replace_data(_chart_data(op["data"], chart))
        else:
            if not any(k in op for k in ("title", "legend", "legend_position", "series")):
                raise ValueError("No chart formatting provided")
            if "title" in op:
                chart.has_title = True
                chart.chart_title.text_frame.text = string(op["title"])
            if "legend" in op:
                chart.has_legend = boolean(op["legend"])
            if "legend_position" in op:
                if not chart.has_legend:
                    raise ValueError("legend_position requires visible legend")
                chart.legend.position = choice(
                    op["legend_position"],
                    {
                        "top": XL_LEGEND_POSITION.TOP,
                        "bottom": XL_LEGEND_POSITION.BOTTOM,
                        "left": XL_LEGEND_POSITION.LEFT,
                        "right": XL_LEGEND_POSITION.RIGHT,
                    },
                )
            if "series" in op:
                if not isinstance(op["series"], list):
                    raise ValueError("series must be array")
                for spec in op["series"]:
                    keys(spec, {"index", "fill", "line_color", "line_width_pt"}, {"index"})
                    series = item(chart.series, spec["index"])
                    _fill_line(series.format, {k: v for k, v in spec.items() if k != "index"})
    elif name == "set_notes":
        keys(op, {"op", "slide", "text"}, {"op", "slide", "text"})
        item(prs.slides, op["slide"]).notes_slide.notes_text_frame.text = string(op["text"])
    else:
        raise ValueError(f"Unsupported PPTX operation: {name}")
    return {}


def inspect(source: Path) -> dict:
    archive = archive_verify(source)
    prs = Presentation(source)
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        shapes = []
        for j, shape in enumerate(slide.shapes, 1):
            entry = {
                "index": j,
                "id": shape.shape_id,
                "name": shape.name,
                "type": str(shape.shape_type),
                "x": shape.left / 914400 if shape.left is not None else None,
                "y": shape.top / 914400 if shape.top is not None else None,
                "width": shape.width / 914400 if shape.width is not None else None,
                "height": shape.height / 914400 if shape.height is not None else None,
            }
            if shape.has_text_frame:
                entry["text"] = shape.text
                entry["paragraphs"] = [
                    {"text": p.text, "runs": [r.text for r in p.runs]} for p in shape.text_frame.paragraphs
                ]
            if shape.has_table:
                entry["table"] = {
                    "rows": len(shape.table.rows),
                    "columns": len(shape.table.columns),
                    "cells": [[c.text for c in row.cells] for row in shape.table.rows],
                }
            if shape.has_chart:
                entry["chart"] = {
                    "type": str(shape.chart.chart_type),
                    "series": [{"name": s.name, "values": list(s.values)} for s in shape.chart.series],
                }
            if shape.shape_type == 13:
                entry["picture"] = {
                    "crop": {k: getattr(shape, "crop_" + k) for k in ("left", "top", "right", "bottom")}
                }
            shapes.append(entry)
        slides.append(
            {
                "index": i,
                "id": slide.slide_id,
                "layout": slide.slide_layout.name,
                "notes": slide.notes_slide.notes_text_frame.text
                if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None
                else None,
                "shapes": shapes,
            }
        )
    return {
        "format": "pptx",
        "width": prs.slide_width / 914400,
        "height": prs.slide_height / 914400,
        "slides": slides,
        "archive": archive,
    }


def edit(source: Path, staged: Path, spec: dict) -> dict:
    ops = operations(spec)
    archive_verify(source)
    prs = Presentation(source)
    before = package_state(prs)
    results = []
    for index, op in enumerate(ops, 1):
        if not isinstance(op, dict):
            raise ValueError("Operation must be object")
        try:
            results.append({"operation": index, "op": op.get("op"), **_apply(prs, op)})
        except (ValueError, KeyError, IndexError, TypeError, AttributeError) as exc:
            raise ValueError(f"Operation {index}: {exc}") from exc
    preserve_package(prs, source, staged, before)
    return {"operations": results}


def verify(source: Path | None, output: Path, spec: dict | None) -> dict:
    archive = archive_verify(output)
    prs = Presentation(output)
    protected = preserved_parts(
        source, output, ("ppt/theme/", "ppt/slideMasters/", "ppt/slideLayouts/", "ppt/notesMasters/")
    )
    checks = (spec or {}).get("checks", [])
    for check in checks:
        if not isinstance(check, dict):
            raise ValueError("Check must be object")
        kind = check.get("kind")
        fields = {
            "slide_count": {"count"},
            "shape_count": {"slide", "count"},
            "text": {"slide", "shape", "paragraph", "run", "text"},
            "contains_text": {"text"},
            "cell_text": {"slide", "shape", "row", "col", "text"},
            "chart_values": {"slide", "shape", "series", "values"},
            "notes": {"slide", "text"},
            "layout": {"slide", "layout"},
            "geometry": {"slide", "shape", "width", "height"},
        }
        if kind not in fields:
            raise ValueError(f"Unsupported PPTX check: {kind}")
        optional = (
            {"paragraph", "run"}
            if kind == "text"
            else {"series"}
            if kind == "chart_values"
            else {"width", "height"}
            if kind == "geometry"
            else set()
        )
        keys(check, fields[kind] | {"kind"}, (fields[kind] - optional) | {"kind"})
        if "run" in check and "paragraph" not in check:
            raise ValueError("run requires paragraph")
        if kind == "geometry" and not any(k in check for k in ("width", "height")):
            raise ValueError("geometry check requires width/height")
        if kind == "slide_count":
            check_equal(len(prs.slides), integer(check["count"], 1), "slide count")
        elif kind == "shape_count":
            check_equal(
                len(item(prs.slides, check["slide"]).shapes), integer(check["count"], 0), "shape count"
            )
        elif kind == "text":
            shape = _shape(prs, check)
            if "run" in check:
                actual = item(_paragraph(shape, check["paragraph"]).runs, check["run"]).text
            elif "paragraph" in check:
                actual = _paragraph(shape, check["paragraph"]).text
            else:
                actual = shape.text
            check_equal(actual, string(check["text"]), "text")
        elif kind == "contains_text":
            content = "\n".join(
                p.text
                for slide in prs.slides
                for shape in slide.shapes
                for tf in _textframes(shape)
                for p in tf.paragraphs
            )
            if string(check["text"]) not in content:
                raise ValueError("Text not found")
        elif kind == "cell_text":
            table = _table(_shape(prs, check))
            check_equal(
                table.cell(
                    integer(check["row"], 1, len(table.rows)) - 1,
                    integer(check["col"], 1, len(table.columns)) - 1,
                ).text,
                string(check["text"]),
                "cell text",
            )
        elif kind == "chart_values":
            shape = _shape(prs, check)
            if not shape.has_chart:
                raise ValueError("Shape is not a chart")
            check_equal(
                list(item(shape.chart.series, check.get("series", 1)).values), check["values"], "chart values"
            )
        elif kind == "notes":
            check_equal(
                item(prs.slides, check["slide"]).notes_slide.notes_text_frame.text,
                string(check["text"]),
                "notes",
            )
        elif kind == "layout":
            check_equal(item(prs.slides, check["slide"]).slide_layout.name, string(check["layout"]), "layout")
        elif kind == "geometry":
            shape = _shape(prs, check)
            for field in ("width", "height"):
                if (
                    field in check
                    and abs(getattr(shape, field) / 914400 - number(check[field], 0, 100)) > 1e-5
                ):
                    raise ValueError("Geometry check failed")
        else:
            raise ValueError(f"Unsupported PPTX check: {kind}")
    return {
        "valid": True,
        "format": "pptx",
        "slides": len(prs.slides),
        "checks": len(checks),
        "protected_parts": protected,
        "archive": archive,
    }
