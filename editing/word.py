"""Chỉnh sửa DOCX trên bản tạm; bảo toàn các run và part không thuộc phạm vi sửa."""

from copy import deepcopy
from lxml import etree
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION_START, WD_ORIENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
from docx.opc.packuri import PackURI
from docx.parts.numbering import NumberingPart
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
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
    "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}
FONT_KEYS = {"name", "size_pt", "bold", "italic", "underline", "color"}


def _font(font, spec):
    keys(spec, FONT_KEYS)
    for key, val in spec.items():
        if key == "name":
            font.name = string(val, True)
        elif key == "size_pt":
            font.size = Pt(number(val, 1, 1638))
        elif key == "color":
            font.color.rgb = RGBColor.from_string(color(val))
        else:
            setattr(font, key, boolean(val))


def _runs(paragraph):
    return [Run(el, paragraph) for el in paragraph._p.xpath(".//w:r")
            if next(el.iterancestors(qn('w:p')), None) is paragraph._p]


def _text(paragraph):
    return "".join(run.text for run in _runs(paragraph))


def _protected_runs(doc):
    from .word_links import _roots
    result = set()
    containers = {qn('w:' + tag) for tag in ('ins', 'del', 'moveFrom', 'moveTo', 'fldSimple', 'sdt')}
    for _, root in _roots(doc):
        fields = protected = 0
        for event, el in etree.iterwalk(root, events=('start', 'end')):
            if el.tag in containers:
                protected += 1 if event == 'start' else -1
            if event != 'start':
                continue
            if el.tag == qn('w:fldChar'):
                kind = el.get(qn('w:fldCharType'))
                fields += 1 if kind == 'begin' else -1 if kind == 'end' and fields else 0
            if el.tag == qn('w:r') and (fields or protected):
                result.add(el)
    return result


def _plain_run(run, protected=()):
    if run._r in protected:
        raise ValueError("Text edit intersects a field or revision")
    if any(c.tag not in {qn("w:rPr"), qn("w:t"), qn("w:tab"), qn("w:br"), qn("w:cr")}
           or c.tag == qn('w:br') and c.get(qn('w:type'), 'textWrapping') != 'textWrapping' for c in run._r):
        raise ValueError("Text edit would remove a field, drawing, note reference or unsupported run")


def _plain_paragraph(paragraph, protected=()):
    if any(c.tag not in {qn("w:pPr"), qn("w:r")} for c in paragraph._p):
        raise ValueError("Text edit on paragraph containing hyperlinks/bookmarks/revisions is unsafe")
    for run in _runs(paragraph):
        _plain_run(run, protected)


def _replace(paragraph, old, new, protected=()):
    runs = _runs(paragraph)
    pieces = [r.text for r in runs]
    text = "".join(pieces)
    if old not in text:
        return 0
    starts, offset = [], 0
    for piece in pieces:
        starts.append(offset)
        offset += len(piece)
    positions, pos = [], 0
    while True:
        pos = text.find(old, pos)
        if pos < 0:
            break
        positions.append(pos)
        pos += len(old)
    for begin in reversed(positions):
        end = begin + len(old)
        first = next(i for i, r in enumerate(runs) if starts[i] + len(r.text) > begin)
        last = next(i for i, r in enumerate(runs) if starts[i] + len(r.text) >= end)
        for r in runs[first : last + 1]:
            _plain_run(r, protected)
        left = runs[first].text[: begin - starts[first]]
        right = runs[last].text[end - starts[last] :]
        if first == last:
            runs[first].text = left + new + right
        else:
            runs[first].text = left + new
            for i in range(first + 1, last):
                runs[i].text = ""
            runs[last].text = right
    return len(positions)


def _all_paragraphs(doc):
    # Dùng XML để bao gồm cả ô bảng lồng nhau, header và footer hiện hữu.
    for el in doc.element.body.xpath(".//w:p"):
        if not any(x.tag == qn('w:txbxContent') for x in el.iterancestors()):
            yield Paragraph(el, doc)
    seen = set()
    for section in doc.sections:
        for kind in (
            "header",
            "footer",
            "first_page_header",
            "first_page_footer",
            "even_page_header",
            "even_page_footer",
        ):
            container = getattr(section, kind)
            if container.is_linked_to_previous:
                continue
            if container.part.partname in seen:
                continue
            seen.add(container.part.partname)
            for el in container._element.xpath(".//w:p"):
                if not any(x.tag == qn('w:txbxContent') for x in el.iterancestors()):
                    yield Paragraph(el, container)


def _paragraph(doc, target):
    keys(target, {"paragraph", "table", "row", "col", "scope", "section"}, {"paragraph"})
    scope = target.get("scope", "body")
    choice(
        scope,
        {
            "body",
            "header",
            "footer",
            "first_page_header",
            "first_page_footer",
            "even_page_header",
            "even_page_footer",
        },
    )
    container = doc if scope == "body" else getattr(item(doc.sections, target.get("section", 1)), scope)
    if "section" in target and scope == "body":
        raise ValueError("section requires header/footer scope")
    if "table" in target:
        table = item(container.tables, target["table"])
        container = table.cell(
            integer(target.get("row"), 1, len(table.rows)) - 1,
            integer(target.get("col"), 1, len(table.columns)) - 1,
        )
    elif "row" in target or "col" in target:
        raise ValueError("row/col requires table")
    return item(container.paragraphs, target["paragraph"])


def _paragraph_format(paragraph, spec):
    keys(
        spec,
        {
            "style",
            "heading",
            "align",
            "font",
            "space_before_pt",
            "space_after_pt",
            "line_spacing",
            "keep_with_next",
            "page_break_before",
            "numbering",
        },
    )
    if "style" in spec:
        paragraph.style = string(spec["style"], True)
    if "heading" in spec:
        paragraph.style = "Heading " + str(integer(spec["heading"], 1, 9))
    if "align" in spec:
        paragraph.alignment = choice(spec["align"], ALIGN)
    if "font" in spec:
        for run in _runs(paragraph):
            _font(run.font, spec["font"])
    for key in ("space_before_pt", "space_after_pt"):
        if key in spec:
            setattr(paragraph.paragraph_format, key[:-3], Pt(number(spec[key], 0, 1584)))
    if "line_spacing" in spec:
        paragraph.paragraph_format.line_spacing = number(spec["line_spacing"], 0.1, 20)
    for key in ("keep_with_next", "page_break_before"):
        if key in spec:
            setattr(paragraph.paragraph_format, key, boolean(spec[key]))
    if "numbering" in spec:
        num = spec["numbering"]
        keys(num, {"num_id", "level"}, {"num_id"})
        num_id = integer(num["num_id"], 0)
        try:
            part = paragraph.part.part_related_by(RT.NUMBERING)
        except KeyError as exc:
            raise ValueError("Document has no numbering part; use define_numbering") from exc
        if not part.element.xpath(f'./w:num[@w:numId="{num_id}"]'):
            raise ValueError("num_id does not exist in numbering part")
        props = paragraph._p.get_or_add_pPr().get_or_add_numPr()
        props.get_or_add_numId().val = num_id
        props.get_or_add_ilvl().val = integer(num.get("level", 0), 0, 8)


def _put_text(paragraph, op, protected=()):
    # set_text thay toàn bộ nội dung; replace_text dành cho bảo toàn định dạng nhiều run.
    _plain_paragraph(paragraph, protected)
    runs = _runs(paragraph)
    if runs:
        runs[0].text = string(op["text"])
        for run in runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(string(op["text"]))
    if "format" in op:
        _paragraph_format(paragraph, op["format"])


def _body_blocks(doc):
    return [el for el in doc.element.body if el.tag in {qn("w:p"), qn("w:tbl")}]


def _place(doc, element, before):
    blocks = _body_blocks(doc)
    idx = integer(before, 1, len(blocks) + 1)
    if idx <= len(blocks):
        blocks[idx - 1].addprevious(element)
    else:
        doc.element.body.insert(len(doc.element.body) - 1, element)


def _closed_ranges(element):
    from collections import Counter
    for stem in ('bookmark', 'commentRange', 'moveFromRange', 'moveToRange', 'perm'):
        starts = Counter(x.get(qn('w:id')) for x in element.iter(qn('w:' + stem + 'Start')))
        ends = Counter(x.get(qn('w:id')) for x in element.iter(qn('w:' + stem + 'End')))
        if starts != ends or any(count != 1 for count in starts.values()):
            raise ValueError('Block edit intersects a partial or ambiguous range: ' + stem)


def _fresh_ids(doc, element):
    from .word_links import _roots
    roots = [root for _, root in _roots(doc)]
    existing = [int(x.get("id")) for root in roots for x in root.iter(qn('wp:docPr')) if x.get("id", "").isdigit()]
    next_id = max(existing, default=0) + 1
    for el in element.xpath(".//wp:docPr"):
        el.set("id", str(next_id))
        next_id += 1
    # Bookmark cloning needs paired IDs and globally unique names.
    existing = [
        int(x.get(qn("w:id")))
        for root in roots for x in root.iter(qn('w:bookmarkStart'))
        if x.get(qn("w:id"), "").isdigit()
    ]
    next_id = max(existing, default=0) + 1
    mapping = {}
    names = {}
    occupied = {x.get(qn('w:name'), '').casefold() for root in roots for x in root.iter(qn('w:bookmarkStart'))}
    for el in element.xpath(".//w:bookmarkStart"):
        while f'clone_{next_id}'.casefold() in occupied:
            next_id += 1
        occupied.add(f'clone_{next_id}'.casefold())
        old = el.get(qn("w:id"))
        mapping[old] = str(next_id)
        names[el.get(qn("w:name"))] = f"clone_{next_id}"
        el.set(qn("w:id"), str(next_id))
        el.set(qn("w:name"), f"clone_{next_id}")
        next_id += 1
    for el in element.xpath(".//w:bookmarkEnd"):
        if el.get(qn("w:id")) not in mapping:
            raise ValueError("Cannot clone partial bookmark")
        el.set(qn("w:id"), mapping[el.get(qn("w:id"))])
    for el in element.xpath(".//w:hyperlink[@w:anchor]"):
        anchor = el.get(qn("w:anchor"))
        if anchor in names:
            el.set(qn("w:anchor"), names[anchor])


def _table(doc, index):
    return item(doc.tables, index)


def _rectangular(table):
    if table._tbl.xpath(".//w:gridSpan | .//w:vMerge"):
        raise ValueError("Row/column mutation on merged tables is unsupported")


def _pictures(doc):
    return doc.element.xpath(".//wp:inline | .//wp:anchor")


def _image_position(el, spec):
    keys(spec, {"x", "y", "relative_to", "wrap"}, {"x", "y"})
    relative = choice(spec.get("relative_to", "page"), {"page", "margin"})
    wrap = choice(spec.get("wrap", "none"), {"none", "square"})
    el.tag = qn("wp:anchor")
    for key, value in {
        "distT": "0",
        "distB": "0",
        "distL": "0",
        "distR": "0",
        "simplePos": "0",
        "relativeHeight": "0",
        "behindDoc": "0",
        "locked": "0",
        "layoutInCell": "1",
        "allowOverlap": "1",
    }.items():
        el.set(key, value)
    for child in list(el):
        if child.tag in {
            qn("wp:simplePos"),
            qn("wp:positionH"),
            qn("wp:positionV"),
            qn("wp:wrapNone"),
            qn("wp:wrapSquare"),
        }:
            el.remove(child)
    simple = OxmlElement("wp:simplePos")
    simple.set("x", "0")
    simple.set("y", "0")
    el.insert(0, simple)
    for axis, field in [("H", "x"), ("V", "y")]:
        position = OxmlElement("wp:position" + axis)
        position.set("relativeFrom", relative)
        offset = OxmlElement("wp:posOffset")
        offset.text = str(int(Inches(number(spec[field], -100, 100))))
        position.append(offset)
        el.insert(1 if axis == "H" else 2, position)
    wrapping = OxmlElement("wp:wrapNone" if wrap == "none" else "wp:wrapSquare")
    if wrap == "square":
        wrapping.set("wrapText", "bothSides")
    extent = el.find(qn("wp:extent"))
    el.insert(list(el).index(extent) + 1, wrapping)


def _apply(doc, op):
    if op.get("op") in {"hyperlink", "bookmark", "toc"}:
        from . import word_links
        handler = getattr(word_links, op["op"])
        return handler(doc, op, _place if op["op"] == "toc" else _paragraph)
    name = op.get("op")
    protected = _protected_runs(doc) if (name in {'replace_text', 'replace_placeholders', 'set_text', 'set_cell', 'delete_run', 'clone_block', 'move_block', 'delete_block'}
                                        or name == 'format_run' and 'text' in op) else set()
    if name in {"replace_text", "replace_placeholders"}:
        if name == "replace_text":
            keys(op, {"op", "find", "replace", "target", "expected_count"}, {"op", "find", "replace"})
            replacements = {string(op["find"], True): string(op["replace"])}
        else:
            keys(op, {"op", "values", "target", "expected_count"}, {"op", "values"})
            if not isinstance(op["values"], dict) or not op["values"]:
                raise ValueError("values must be nonempty object")
            replacements = {"{{" + string(k, True) + "}}": string(v) for k, v in op["values"].items()}
        paragraphs = [_paragraph(doc, op["target"])] if "target" in op else list(_all_paragraphs(doc))
        count = sum(_replace(p, old, new, protected) for old, new in replacements.items() for p in paragraphs)
        if "expected_count" in op:
            check_equal(count, integer(op["expected_count"], 0), "replacement count")
        if not count:
            raise ValueError("No replacement matched")
        return {"replacements": count}
    if name in {"set_text", "format_paragraph", "format_run", "insert_run", "delete_run"}:
        allowed = {
            "set_text": {"op", "target", "text", "format"},
            "format_paragraph": {"op", "target", "format"},
            "format_run": {"op", "target", "run", "text", "format"},
            "insert_run": {"op", "target", "run", "text", "format"},
            "delete_run": {"op", "target", "run"},
        }[name]
        required = (
            {"op", "target"}
            | ({"text"} if name in {"set_text", "insert_run"} else set())
            | ({"run"} if name.endswith("_run") else set())
        )
        if name in {"format_paragraph", "format_run"}:
            required.add("format")
        keys(op, allowed, required)
        if name.startswith("format_") and not op["format"]:
            raise ValueError("format must be nonempty")
        p = _paragraph(doc, op["target"])
        if name == "set_text":
            _put_text(p, op, protected)
        elif name == "format_paragraph":
            _paragraph_format(p, op["format"])
        elif name == "format_run":
            run = item(_runs(p), op["run"])
            _font(run.font, op["format"])
            if "text" in op:
                _plain_run(run, protected)
                run.text = string(op["text"])
        elif name == "insert_run":
            runs = _runs(p)
            idx = integer(op["run"], 1, len(runs) + 1)
            run = p.add_run(string(op["text"]))
            if idx <= len(runs):
                runs[idx - 1]._r.addprevious(run._r)
            if "format" in op:
                _font(run.font, op["format"])
        else:
            run = item(_runs(p), op["run"])
            _plain_run(run, protected)
            run._r.getparent().remove(run._r)
    elif name == "insert_paragraph":
        keys(op, {"op", "before", "text", "format"}, {"op", "before", "text"})
        p = doc.add_paragraph(string(op["text"]))
        p._p.getparent().remove(p._p)
        _place(doc, p._p, op["before"])
        if "format" in op:
            _paragraph_format(p, op["format"])
    elif name in {"delete_block", "move_block", "clone_block"}:
        keys(
            op,
            {"op", "block", "before"} if name != "delete_block" else {"op", "block"},
            {"op", "block"} | ({"before"} if name != "delete_block" else set()),
        )
        el = item(_body_blocks(doc), op["block"])
        if el.xpath(".//w:sectPr"):
            raise ValueError("Block contains a section boundary")
        _closed_ranges(el)
        if any(run in protected for run in el.iter(qn('w:r'))):
            raise ValueError('Block edit intersects a field or revision')
        if name == 'clone_block' and el.xpath('.//w:commentRangeStart | .//w:commentReference'):
            raise ValueError('Cannot clone comment ranges or references')
        if name == "delete_block":
            el.getparent().remove(el)
        elif name == "clone_block":
            clone = deepcopy(el)
            _fresh_ids(doc, clone)
            _place(doc, clone, op["before"])
        else:
            before = integer(op["before"], 1, len(_body_blocks(doc)) + 1)
            origin = op["block"]
            el.getparent().remove(el)
            _place(doc, el, before - 1 if before > origin else before)
    elif name == "insert_table":
        keys(op, {"op", "before", "rows", "style"}, {"op", "before", "rows"})
        rows = op["rows"]
        if not isinstance(rows, list) or not rows or not isinstance(rows[0], list) or not rows[0]:
            raise ValueError("rows must be nonempty rectangular array")
        if any(not isinstance(r, list) or len(r) != len(rows[0]) for r in rows):
            raise ValueError("Table must be rectangular")
        table = doc.add_table(rows=len(rows), cols=len(rows[0]))
        for row, values in zip(table.rows, rows):
            for cell, value in zip(row.cells, values):
                cell.text = string(value)
        if "style" in op:
            table.style = string(op["style"], True)
        table._tbl.getparent().remove(table._tbl)
        _place(doc, table._tbl, op["before"])
    elif name in {
        "insert_row",
        "delete_row",
        "insert_column",
        "delete_column",
        "merge_cells",
        "format_cell",
        "format_table",
        "set_cell",
    }:
        fields = {
            "insert_row": {"table", "row", "values"},
            "delete_row": {"table", "row"},
            "insert_column": {"table", "col", "width", "values"},
            "delete_column": {"table", "col"},
            "merge_cells": {"table", "row", "col", "end_row", "end_col"},
            "format_cell": {"table", "row", "col", "format"},
            "format_table": {"table", "style", "autofit"},
            "set_cell": {"table", "row", "col", "text", "format"},
        }[name]
        required = (
            {"table"} | ({"row"} if "row" in fields else set()) | ({"col"} if "col" in fields else set())
        )
        if name == "merge_cells":
            required |= {"end_row", "end_col"}
        if name == "format_cell":
            required.add("format")
        if name == "set_cell":
            required.add("text")
        if name == "insert_column":
            required.add("width")
        keys(op, fields | {"op"}, required | {"op"})
        table = _table(doc, op["table"])
        if name in {"insert_row", "delete_row", "insert_column", "delete_column"}:
            _rectangular(table)
            if name == "insert_row":
                idx = integer(op["row"], 1, len(table.rows) + 1)
                new = table.add_row()
                if idx <= len(table.rows) - 1:
                    table.rows[idx - 1]._tr.addprevious(new._tr)
                cells = new.cells
            elif name == "delete_row":
                if len(table.rows) == 1:
                    raise ValueError("Cannot delete final table row")
                row = item(table.rows, op["row"])
                row._tr.getparent().remove(row._tr)
                return {}
            elif name == "insert_column":
                idx = integer(op["col"], 1, len(table.columns) + 1)
                new = table.add_column(Inches(number(op["width"], 0.01, 22)))
                grid = table._tbl.tblGrid
                if idx < len(table.columns):
                    grid[idx - 1].addprevious(grid[-1])
                for row in table.rows:
                    if idx < len(row.cells):
                        row.cells[idx - 1]._tc.addprevious(row.cells[-1]._tc)
                cells = [row.cells[idx - 1] for row in table.rows]
            else:
                if len(table.columns) == 1:
                    raise ValueError("Cannot delete final table column")
                idx = integer(op["col"], 1, len(table.columns)) - 1
                for row in table.rows:
                    row._tr.remove(row.cells[idx]._tc)
                table._tbl.tblGrid.remove(table._tbl.tblGrid[idx])
                return {}
            values = op.get("values", [""] * len(cells))
            if not isinstance(values, list) or len(values) != len(cells):
                raise ValueError("values length mismatch")
            for cell, value in zip(cells, values):
                cell.text = string(value)
        elif name == "merge_cells":
            r = integer(op["row"], 1, len(table.rows))
            c = integer(op["col"], 1, len(table.columns))
            er = integer(op["end_row"], r, len(table.rows))
            ec = integer(op["end_col"], c, len(table.columns))
            if r == er and c == ec:
                raise ValueError("Merge requires at least two cells")
            table.cell(r - 1, c - 1).merge(table.cell(er - 1, ec - 1))
        elif name == "format_table":
            if not any(k in op for k in ("style", "autofit")):
                raise ValueError("No table formatting provided")
            if "style" in op:
                table.style = string(op["style"], True)
            if "autofit" in op:
                table.autofit = boolean(op["autofit"])
        else:
            cell = table.cell(
                integer(op["row"], 1, len(table.rows)) - 1, integer(op["col"], 1, len(table.columns)) - 1
            )
            if name == "set_cell":
                if cell._tc.xpath(".//w:drawing | .//w:fldChar | .//w:instrText | .//w:tbl"):
                    raise ValueError("set_cell would discard drawing, field, or nested table")
                text = string(op["text"])
                paragraphs = cell.paragraphs
                for paragraph in paragraphs:
                    _plain_paragraph(paragraph, protected)
                _put_text(paragraphs[0], {"text": text}, protected)
                for extra in paragraphs[1:]:
                    extra._p.getparent().remove(extra._p)
            if "format" in op:
                spec = op["format"]
                keys(spec, {"fill", "vertical", "font", "align", "width"})
                if "fill" in spec:
                    pr = cell._tc.get_or_add_tcPr()
                    shd = pr.find(qn("w:shd"))
                    if shd is None:
                        shd = OxmlElement("w:shd")
                        pr.append(shd)
                    shd.set(qn("w:fill"), color(spec["fill"]))
                if "vertical" in spec:
                    cell.vertical_alignment = choice(
                        spec["vertical"],
                        {
                            "top": WD_CELL_VERTICAL_ALIGNMENT.TOP,
                            "center": WD_CELL_VERTICAL_ALIGNMENT.CENTER,
                            "bottom": WD_CELL_VERTICAL_ALIGNMENT.BOTTOM,
                        },
                    )
                if "width" in spec:
                    cell.width = Inches(number(spec["width"], 0.01, 22))
                for p in cell.paragraphs:
                    _paragraph_format(p, {k: v for k, v in spec.items() if k in {"font", "align"}})
    elif name in {"add_image", "replace_image", "delete_image", "format_image"}:
        fields = {
            "add_image": {"target", "path", "width", "height", "position"},
            "replace_image": {"image", "path", "width", "height"},
            "delete_image": {"image"},
            "format_image": {"image", "width", "height", "position"},
        }[name]
        required = (
            {"target", "path"}
            if name == "add_image"
            else {"image"} | ({"path"} if name == "replace_image" else set())
        )
        keys(op, fields | {"op"}, required | {"op"})
        if name == "format_image" and not any(k in op for k in ("width", "height", "position")):
            raise ValueError("No image formatting provided")
        if name == "add_image":
            p = _paragraph(doc, op["target"])
            kwargs = {k: Inches(number(op[k], 0.01, 22)) for k in ("width", "height") if k in op}
            el = p.add_run().add_picture(string(op["path"], True), **kwargs)._inline
        else:
            el = item(_pictures(doc), op["image"])
        if name == "delete_image":
            el.getparent().remove(el)
            return {}
        if name == "replace_image":
            rid, _ = doc.part.get_or_add_image(string(op["path"], True))
            blips = el.xpath(".//a:blip")
            if len(blips) != 1:
                raise ValueError("Unsupported picture XML")
            blips[0].set(qn("r:embed"), rid)
            blips[0].attrib.pop(qn("r:link"), None)
        extent = el.find(qn("wp:extent"))
        for key, attr in [("width", "cx"), ("height", "cy")]:
            if key in op:
                value = str(int(Inches(number(op[key], 0.01, 22))))
                extent.set(attr, value)
                for ext in el.xpath(".//a:xfrm/a:ext"):
                    ext.set(attr, value)
        if "position" in op:
            _image_position(el, op["position"])
    elif name == "define_numbering":
        keys(op, {"op", "num_id", "abstract_id", "levels"}, {"op", "num_id", "abstract_id", "levels"})
        num_id = integer(op["num_id"], 1)
        abstract_id = integer(op["abstract_id"], 0)
        try:
            part = doc.part.part_related_by(RT.NUMBERING)
        except KeyError:
            part = NumberingPart.load(
                PackURI("/word/numbering.xml"),
                CT.WML_NUMBERING,
                b'<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
                doc.part.package,
            )
            doc.part.relate_to(part, RT.NUMBERING)
        if part.element.xpath(f'./w:num[@w:numId="{num_id}"]') or part.element.xpath(
            f'./w:abstractNum[@w:abstractNumId="{abstract_id}"]'
        ):
            raise ValueError("Numbering ID already exists")
        levels = op["levels"]
        if not isinstance(levels, list) or not levels or len(levels) > 9:
            raise ValueError("levels must contain 1..9 entries")
        abstract = OxmlElement("w:abstractNum")
        abstract.set(qn("w:abstractNumId"), str(abstract_id))
        seen = set()
        for spec in levels:
            keys(
                spec,
                {"level", "format", "text", "start", "left_twips", "hanging_twips"},
                {"level", "format", "text"},
            )
            level = integer(spec["level"], 0, 8)
            if level in seen:
                raise ValueError("Duplicate numbering level")
            seen.add(level)
            lvl = OxmlElement("w:lvl")
            lvl.set(qn("w:ilvl"), str(level))
            fmt = choice(
                spec["format"],
                {"decimal", "bullet", "lowerLetter", "upperLetter", "lowerRoman", "upperRoman"},
            )
            for tag, value in [
                ("start", integer(spec.get("start", 1), 0)),
                ("numFmt", fmt),
                ("lvlText", string(spec["text"], True)),
            ]:
                child = OxmlElement("w:" + tag)
                child.set(qn("w:val"), str(value))
                lvl.append(child)
            props = OxmlElement("w:pPr")
            ind = OxmlElement("w:ind")
            ind.set(qn("w:left"), str(integer(spec.get("left_twips", 720 * (level + 1)), 0)))
            ind.set(qn("w:hanging"), str(integer(spec.get("hanging_twips", 360), 0)))
            props.append(ind)
            lvl.append(props)
            abstract.append(lvl)
        first_num = part.element.find(qn("w:num"))
        if first_num is None:
            part.element.append(abstract)
        else:
            first_num.addprevious(abstract)
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), str(num_id))
        child = OxmlElement("w:abstractNumId")
        child.set(qn("w:val"), str(abstract_id))
        num.append(child)
        part.element.append(num)
    elif name in {"format_section", "add_section"}:
        fields = {"section", "format"} if name == "format_section" else {"start", "format"}
        keys(op, fields | {"op"}, {"op", "section", "format"} if name == "format_section" else {"op"})
        section = (
            item(doc.sections, op["section"])
            if name == "format_section"
            else doc.add_section(
                choice(
                    op.get("start", "new_page"),
                    {
                        "new_page": WD_SECTION_START.NEW_PAGE,
                        "continuous": WD_SECTION_START.CONTINUOUS,
                        "odd_page": WD_SECTION_START.ODD_PAGE,
                        "even_page": WD_SECTION_START.EVEN_PAGE,
                    },
                )
            )
        )
        spec = op.get("format", {})
        keys(
            spec,
            {
                "top_margin",
                "bottom_margin",
                "left_margin",
                "right_margin",
                "header_distance",
                "footer_distance",
                "page_width",
                "page_height",
                "orientation",
                "different_first_page",
            },
        )
        for k, v in spec.items():
            if k == "orientation":
                section.orientation = choice(
                    v, {"portrait": WD_ORIENT.PORTRAIT, "landscape": WD_ORIENT.LANDSCAPE}
                )
            elif k == "different_first_page":
                section.different_first_page_header_footer = boolean(v)
            else:
                setattr(section, k, Inches(number(v, 0.01 if k in {"page_width", "page_height"} else 0, 22)))
        if (
            section.page_width <= section.left_margin + section.right_margin
            or section.page_height <= section.top_margin + section.bottom_margin
        ):
            raise ValueError("Section margins leave no body area")
    elif name in {"set_header", "set_footer", "add_page_number"}:
        fields = (
            {"section", "variant", "text", "align", "font"}
            if name != "add_page_number"
            else {"section", "variant", "location", "align", "font"}
        )
        keys(op, fields | {"op"}, {"op"} | ({"text"} if name != "add_page_number" else set()))
        section = item(doc.sections, op.get("section", 1))
        variant = choice(
            op.get("variant", "default"), {"default": "", "first": "first_page_", "even": "even_page_"}
        )
        location = (
            choice(op.get("location", "footer"), {"header", "footer"})
            if name == "add_page_number"
            else name[4:]
        )
        container = getattr(section, variant + location)
        inherited = None
        inherited_rels = []
        if name == "add_page_number" and container.is_linked_to_previous:
            inherited = deepcopy(container._element)
            inherited_rels = list(container.part.rels.values())
        container.is_linked_to_previous = False
        if inherited is not None:
            for child in list(container._element):
                container._element.remove(child)
            changes = {}
            for rel in inherited_rels:
                changes[rel.rId] = container.part.relate_to(
                    rel.target_ref if rel.is_external else rel.target_part,
                    rel.reltype,
                    is_external=rel.is_external,
                )
            ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            for child in inherited:
                for el in child.iter():
                    for key, value in list(el.attrib.items()):
                        if key.startswith("{" + ns + "}") and value in changes:
                            el.set(key, changes[value])
                container._element.append(child)
        if not container.paragraphs:
            container.add_paragraph()
        p = container.paragraphs[0]
        if name != "add_page_number":
            for child in list(container._element):
                container._element.remove(child)
            p = container.add_paragraph(string(op["text"]))
        else:
            field = OxmlElement("w:fldSimple")
            field.set(qn("w:instr"), "PAGE")
            run = OxmlElement("w:r")
            t = OxmlElement("w:t")
            t.text = "1"
            run.append(t)
            field.append(run)
            p._p.append(field)
        _paragraph_format(p, {k: v for k, v in op.items() if k in {"align", "font"}})
    elif name == "page_break":
        keys(op, {"op", "target"}, {"op", "target"})
        _paragraph(doc, op["target"]).add_run().add_break(WD_BREAK.PAGE)
    else:
        raise ValueError(f"Unsupported DOCX operation: {name}")
    return {}


def inspect(source: Path) -> dict:
    archive = archive_verify(source)
    doc = Document(source)
    return {
        "format": "docx",
        "paragraphs": [
            {
                "index": i,
                "text": _text(p),
                "style": p.style.name,
                "runs": [
                    {
                        "text": r.text,
                        "bold": r.bold,
                        "italic": r.italic,
                        "size_pt": r.font.size.pt if r.font.size else None,
                    }
                    for r in _runs(p)
                ],
            }
            for i, p in enumerate(doc.paragraphs, 1)
        ],
        "blocks": [
            {"index": i, "type": "paragraph" if el.tag == qn("w:p") else "table"}
            for i, el in enumerate(_body_blocks(doc), 1)
        ],
        "tables": [
            {
                "index": i,
                "rows": len(t.rows),
                "columns": len(t.columns),
                "cells": [[c.text for c in row.cells] for row in t.rows],
            }
            for i, t in enumerate(doc.tables, 1)
        ],
        "images": [
            {
                "index": i,
                "width": int(el.find(qn("wp:extent")).get("cx")) / 914400,
                "height": int(el.find(qn("wp:extent")).get("cy")) / 914400,
                "floating": el.tag == qn("wp:anchor"),
            }
            for i, el in enumerate(_pictures(doc), 1)
        ],
        "sections": len(doc.sections),
        "archive": archive,
    }


def edit(source: Path, staged: Path, spec: dict) -> dict:
    ops = operations(spec)
    archive_verify(source)
    doc = Document(source)
    before = package_state(doc)
    results = []
    for index, op in enumerate(ops, 1):
        if not isinstance(op, dict):
            raise ValueError("Operation must be object")
        try:
            results.append({"operation": index, "op": op.get("op"), **_apply(doc, op)})
        except (ValueError, KeyError, IndexError, TypeError, AttributeError) as exc:
            raise ValueError(f"Operation {index}: {exc}") from exc
    if not _body_blocks(doc):
        doc.add_paragraph()
    preserve_package(doc, source, staged, before)
    return {"operations": results}


def verify(source: Path | None, output: Path, spec: dict | None) -> dict:
    archive = archive_verify(output)
    doc = Document(output)
    protected = preserved_parts(source, output, ("word/theme/",))
    checks = (spec or {}).get("checks", [])
    for c in checks:
        if not isinstance(c, dict):
            raise ValueError("Check must be object")
        kind = c.get("kind")
        fields = {
            "paragraph_text": {"target", "text"},
            "contains_text": {"text"},
            "paragraph_count": {"count"},
            "table_count": {"count"},
            "image_count": {"count"},
            "section_count": {"count"},
            "cell_text": {"table", "row", "col", "text"},
        }
        if kind not in fields:
            raise ValueError(f"Unsupported DOCX check: {kind}")
        keys(c, fields[kind] | {"kind"}, fields[kind] | {"kind"})
        if kind == "paragraph_text":
            check_equal(_text(_paragraph(doc, c["target"])), string(c["text"]), "paragraph text")
        elif kind == "contains_text":
            text = string(c["text"])
            content = "\n".join(_text(p) for p in _all_paragraphs(doc))
            if text not in content:
                raise ValueError(f"Text not found: {text!r}")
        elif kind in {"paragraph_count", "table_count", "image_count", "section_count"}:
            actual = {
                "paragraph_count": len(doc.paragraphs),
                "table_count": len(doc.tables),
                "image_count": len(_pictures(doc)),
                "section_count": len(doc.sections),
            }[kind]
            check_equal(actual, integer(c["count"], 0), kind)
        elif kind == "cell_text":
            table = _table(doc, c["table"])
            check_equal(
                table.cell(
                    integer(c["row"], 1, len(table.rows)) - 1, integer(c["col"], 1, len(table.columns)) - 1
                ).text,
                string(c["text"]),
                "cell text",
            )
        else:
            raise ValueError(f"Unsupported DOCX check: {kind}")
    return {
        "valid": True,
        "format": "docx",
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "images": len(_pictures(doc)),
        "sections": len(doc.sections),
        "checks": len(checks),
        "protected_parts": protected,
        "archive": archive,
    }
