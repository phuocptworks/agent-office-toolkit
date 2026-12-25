"""Đọc nội dung ô XLSX theo dạng streaming.

Chỉ trả ô thực sự có trong XML, nên bộ nhớ không phụ thuộc vùng khai báo của
sheet. Một sheet khai A1:AME1048576 với 100 ô chỉ tốn công của 100 ô đó.
"""

import posixpath
import zipfile

from lxml import etree as E

from .excel import Q, REL, _value, bounds, col_name, coord, xml

DEFAULT_LIMIT = 5000


class Reader:
    """Mở chỉ đọc; khác excel.Package, không từ chối workbook có macro hay link ngoài."""

    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.names = set(self.z.namelist())

    def part(self, name):
        return xml(self.z.read(name)) if name in self.names else None

    def sheets(self):
        rels = {}
        for x in self.part("xl/_rels/workbook.xml.rels"):
            target = x.get("Target") or ""
            rels[x.get("Id")] = (
                target.lstrip("/") if target.startswith("/") else posixpath.normpath("xl/" + target)
            )
        for x in self.part("xl/workbook.xml").find(Q + "sheets"):
            yield x.get("name"), x.get("state") or "visible", rels.get(x.get("{" + REL + "}id"))


def _color(element):
    if element is None:
        return None
    if element.get("rgb"):
        return element.get("rgb")[-6:].upper()
    for key in ("theme", "indexed"):
        if element.get(key) is not None:
            tint = element.get("tint")
            return f"{key}:{element.get(key)}" + (f":{tint}" if tint else "")
    return None


def _on(parent, tag):
    x = parent.find(Q + tag)
    return x is not None and x.get("val", "1") not in ("0", "false", "none")


def _font(element):
    """Chỉ giữ thuộc tính mang nghĩa khi đọc: màu, đậm, nghiêng, gạch."""
    if element is None:
        return {}
    result = {"color": _color(element.find(Q + "color"))}
    for key, tag in (("bold", "b"), ("italic", "i"), ("strike", "strike"), ("underline", "u")):
        result[key] = _on(element, tag) or None
    return {k: v for k, v in result.items() if v}


def _styles(reader):
    root = reader.part("xl/styles.xml")
    if root is None:
        return []

    def items(tag):
        group = root.find(Q + tag)
        return list(group.iterchildren(tag=E.Element)) if group is not None else []

    formats = {x.get("numFmtId"): x.get("formatCode") for x in items("numFmts")}
    fonts = [_font(x) for x in items("fonts")]
    fills = []
    for x in items("fills"):
        pattern = x.find(Q + "patternFill")
        solid = pattern is not None and pattern.get("patternType") not in (None, "none", "gray125")
        fills.append((_color(pattern.find(Q + "fgColor")) or "auto") if solid else None)
    result = []
    for x in items("cellXfs"):
        style = dict(fonts[int(x.get("fontId", 0))]) if fonts else {}
        fill = fills[int(x.get("fillId", 0))] if fills else None
        if fill:
            style["fill"] = fill
        number = x.get("numFmtId", "0")
        if number != "0":
            style["number_format"] = formats.get(number, "builtin:" + number)
        result.append(style)
    return result


def _text(item):
    """Chuỗi hiển thị và các đoạn rich text; bỏ phần phiên âm rPh."""
    runs = []
    for child in item:
        if child.tag == Q + "t":
            runs.append(({}, child.text or ""))
        elif child.tag == Q + "r":
            t = child.find(Q + "t")
            runs.append((_font(child.find(Q + "rPr")), (t.text or "") if t is not None else ""))
    merged = []
    for style, text in runs:
        if merged and merged[-1][0] == style:
            merged[-1] = (style, merged[-1][1] + text)
        else:
            merged.append((style, text))
    rich = [{**style, "text": text} for style, text in merged]
    return "".join(t for _, t in runs), rich if any(style for style, _ in merged) else None


def _strings(reader):
    result = []
    if "xl/sharedStrings.xml" in reader.names:
        with reader.z.open("xl/sharedStrings.xml") as stream:
            for _, si in E.iterparse(stream, tag=Q + "si", resolve_entities=False, no_network=True):
                result.append(_text(si))
                _release(si)
    return result


def _release(element):
    element.clear()
    while element.getprevious() is not None:
        del element.getparent()[0]


def _area(reference):
    left, top, right, bottom = bounds(reference.replace("$", "").upper())
    return lambda column, row: left <= column <= right and top <= row <= bottom


X14 = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}"
XM = "{http://schemas.microsoft.com/office/excel/2006/main}"
LAYOUT_TAGS = [Q + t for t in (
    "sheetPr", "sheetView", "sheetFormatPr", "col", "autoFilter", "dataValidation", "conditionalFormatting",
    "hyperlink", "pageMargins", "pageSetup", "headerFooter", "drawing")] + [X14 + "dataValidation"]


def _attrs(x, *names):
    """Thuộc tính có mặt, đổi số và boolean sang kiểu JSON."""
    result = {}
    for name in names:
        value = x.get(name)
        if value is not None:
            if value in ("true", "false"):
                result[name] = value == "true"
                continue
            try:
                result[name] = float(value) if "." in value else int(value)
            except ValueError:
                result[name] = value
    return result


def _layout_part(layout, x):
    """Ghi một phần tử thiết lập trang tính vào layout."""
    tag = E.QName(x).localname
    if tag == "sheetPr":
        color = _color(x.find(Q + "tabColor"))
        if color:
            layout["tab_color"] = color
    elif tag == "sheetView":
        layout["view"] = _attrs(x, "showGridLines", "zoomScale")
        pane = x.find(Q + "pane")
        if pane is not None:
            layout["freeze"] = pane.get("topLeftCell") if pane.get("state", "").startswith("frozen") else "split"
    elif tag == "sheetFormatPr":
        layout["default"] = _attrs(x, "defaultRowHeight", "defaultColWidth", "baseColWidth")
    elif tag == "col":
        first, last = col_name(int(x.get("min"))), col_name(int(x.get("max")))
        layout["columns"].append({"columns": first if first == last else f"{first}:{last}",
                                  **_attrs(x, "width", "hidden", "outlineLevel")})
    elif tag == "autoFilter":
        layout["auto_filter"] = x.get("ref")
    elif tag == "dataValidation":
        entry = {"range": x.get("sqref") or x.findtext(XM + "sqref"),
                 **_attrs(x, "type", "operator", "allowBlank", "error", "prompt")}
        for name in ("formula1", "formula2"):
            f = x.find(Q + name) if x.tag.startswith(Q) else x.find(f"{X14}{name}/{XM}f")
            if f is not None:
                entry[name] = f.text
        layout["validations"].append(entry)
    elif tag == "conditionalFormatting":
        for rule in x.iterchildren(Q + "cfRule"):
            layout["conditional_formats"].append({
                "range": x.get("sqref"), **_attrs(rule, "type", "operator", "priority", "stopIfTrue", "text"),
                "formulas": [f.text for f in rule.iterchildren(Q + "formula")]})
    elif tag == "hyperlink":
        layout["hyperlinks"].append({"cell": x.get("ref"), "_rid": x.get("{" + REL + "}id"),
                                     "target": "#" + x.get("location") if x.get("location") else None})
    elif tag == "drawing":
        layout["has_drawings"] = True
    elif tag == "headerFooter":
        layout["print"]["header_footer"] = {E.QName(c).localname: c.text for c in x.iterchildren(tag=E.Element) if c.text}
    else:
        layout["print"].update({"margins": dict(_attrs(x, *x.keys()))} if tag == "pageMargins" else _attrs(
            x, "orientation", "paperSize", "scale", "fitToWidth", "fitToHeight"))


def _row_layout(layout, look, row):
    if not look:
        return
    last = layout["rows"][-1] if layout["rows"] else None
    if last and last["_last"] == row - 1 and last["_look"] == look:
        last["_last"] = row
    else:
        layout["rows"].append({"_first": row, "_last": row, "_look": look})


def _resolve_links_and_comments(reader, part, hyperlinks):
    folder, name = posixpath.split(part)
    rels = reader.part(f"{folder}/_rels/{name}.rels")
    targets, comments = {}, []
    for x in rels.iterchildren(tag=E.Element) if rels is not None else ():
        targets[x.get("Id")] = x.get("Target")
        if x.get("Type", "").endswith("/comments"):
            target = x.get("Target")
            path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(f"{folder}/{target}")
            root = reader.part(path)
            if root is not None:
                authors = [a.text for a in root.iter(Q + "author")]
                for c in root.iter(Q + "comment"):
                    idx = int(c.get("authorId", 0))
                    author = authors[idx] if 0 <= idx < len(authors) else None
                    text_el = c.find(Q + "text")
                    comments.append({"cell": c.get("ref"), "author": author,
                                     "text": _text(text_el)[0] if text_el is not None else ""})
    for link in hyperlinks:
        rid = link.pop("_rid")
        link["target"] = (targets.get(rid) or "") + (link["target"] or "") or None
    return comments


def _finish_layout(reader, part, layout, names):
    """Gộp hàng giống nhau, nối link và comment từ các part liên quan."""
    layout["rows"] = [{"rows": f"{r['_first']}:{r['_last']}", **{"height" if k == "ht" else k: v for k, v in r["_look"].items()}}
                      for r in layout["rows"]]
    comments = _resolve_links_and_comments(reader, part, layout["hyperlinks"])
    if comments:
        layout["comments"] = comments
    for key, label in (("_xlnm.Print_Area", "area"), ("_xlnm.Print_Titles", "titles")):
        if key in names:
            layout["print"][label] = names[key]
    local_names = {k: v for k, v in names.items() if k not in ("_xlnm.Print_Area", "_xlnm.Print_Titles")}
    if local_names:
        layout["defined_names"] = local_names
    return {k: v for k, v in layout.items() if v}


def _names(reader):
    """Defined names theo sheet index; None là phạm vi cả workbook."""
    result = {}
    group = reader.part("xl/workbook.xml").find(Q + "definedNames")
    for x in group.iterchildren(tag=E.Element) if group is not None else ():
        scope = x.get("localSheetId")
        result.setdefault(int(scope) if scope is not None else None, {})[x.get("name")] = x.text
    return result


def _used(box):
    return f"{col_name(box[0])}{box[1]}:{col_name(box[2])}{box[3]}" if box else None


def _read_sheet(
    reader,
    index,
    name,
    state,
    part,
    strings,
    styles,
    names,
    *,
    inside=None,
    needle=None,
    with_styles=False,
    with_layout=False,
    with_meta=False,
    empty_styled_limit=0,
    limit=DEFAULT_LIMIT,
    returned=0,
    matched=0,
):
    sheet = {"name": name, "state": state, "declared_range": None, "used_range": None, "merged": []}
    cells, box, masters, empty_styled = [], None, {}, 0
    if part not in reader.names or not part.startswith("xl/worksheets/"):
        return {**sheet, "cells": cells, "note": "not a worksheet"}, returned, matched
    row = column = 0
    row_look = None
    tags = [Q + t for t in ("row", "c", "mergeCell", "dimension")]
    layout, meta_links = None, []
    if with_layout:
        tags += LAYOUT_TAGS
        layout = {"columns": [], "rows": [], "print": {}, "validations": [], "conditional_formats": [],
                  "hyperlinks": []}
    elif with_meta:
        tags.append(Q + "hyperlink")
    with reader.z.open(part) as stream:
        for event, x in E.iterparse(
            stream, events=("start", "end"), tag=tags, resolve_entities=False, no_network=True
        ):
            if x.tag == Q + "row":
                if event == "start":
                    row, column = int(x.get("r") or row + 1), 0
                    row_look = _attrs(x, "ht", "hidden", "outlineLevel") if with_layout else None
                else:
                    if with_layout and row_look:
                        _row_layout(layout, row_look, row)
                    row_look = None
                    _release(x)
                continue
            if event == "start":
                continue
            if with_layout and x.tag in LAYOUT_TAGS:
                _layout_part(layout, x)
                continue
            if with_meta and not with_layout and x.tag == Q + "hyperlink":
                meta_links.append({"cell": x.get("ref"), "_rid": x.get("{" + REL + "}id"),
                                   "target": "#" + x.get("location") if x.get("location") else None})
                continue
            if x.tag == Q + "dimension":
                sheet["declared_range"] = x.get("ref")
                continue
            if x.tag == Q + "mergeCell":
                sheet["merged"].append(x.get("ref"))
                continue
            if x.get("r"):
                # Tọa độ của ô quyết định, vì row@r là tùy chọn.
                column, row = coord(x.get("r"))
            else:
                column += 1
            address = col_name(column) + str(row)
            kind, rich = x.get("t"), None
            raw, formula = x.find(Q + "v"), x.find(Q + "f")
            if kind == "s" and raw is not None:
                value, rich = strings[int(raw.text)]
            elif kind == "inlineStr" and x.find(Q + "is") is not None:
                value, rich = _text(x.find(Q + "is"))
            else:
                value = _value(x, kind, raw, None)
            entry = {"cell": address, "value": value}
            if kind in ("b", "e", "d"):
                entry["value_type"] = {"b": "boolean", "e": "error", "d": "date"}[kind]
            if formula is not None:
                shared = formula.get("si") if formula.get("t") == "shared" else None
                if formula.text:
                    entry["formula"] = "=" + formula.text
                    if shared is not None:
                        masters[shared] = address
                elif shared is not None:
                    entry["shared_formula_from"] = masters.get(shared)
            style = int(x.get("s", 0))
            _release(x)
            style_dict = styles[style] if with_styles and style < len(styles) else {}
            if value in (None, "") and formula is None:
                if not (with_styles and empty_styled_limit and style_dict):
                    continue
                if empty_styled >= empty_styled_limit:
                    sheet["styled_empty_truncated"] = True
                    continue
                empty_styled += 1
                entry.update(style_dict)
                cells.append(entry)
                continue
            box = (
                [min(box[0], column), min(box[1], row), max(box[2], column), max(box[3], row)]
                if box
                else [column, row, column, row]
            )
            if inside and not inside(column, row):
                continue
            if needle and needle not in f"{value}\n{entry.get('formula', '')}".casefold():
                continue
            matched += 1
            if returned >= limit:
                continue
            returned += 1
            if with_styles:
                entry.update(style_dict)
                if rich:
                    entry["runs"] = rich
            cells.append(entry)
    sheet["used_range"] = _used(box)
    if with_layout:
        sheet["layout"] = _finish_layout(reader, part, layout, names.get(index, {}))
    elif with_meta:
        sheet["comments"] = _resolve_links_and_comments(reader, part, meta_links)
        sheet["hyperlinks"] = meta_links
    return {**sheet, "cells": cells}, returned, matched


def read(source, options=None):
    options = options or {}
    wanted = options.get("sheets") or []
    inside = _area(options["range"]) if options.get("range") else None
    needle = options["find"].casefold() if options.get("find") else None
    with_styles = bool(options.get("styles"))
    with_layout = bool(options.get("layout"))
    limit = options.get("limit", DEFAULT_LIMIT)
    if type(limit) is not int or limit < 1:
        raise ValueError("limit must be a positive integer")
    reader = Reader(source)
    try:
        listed = list(reader.sheets())
        missing = [name for name in wanted if name not in [x[0] for x in listed]]
        if missing:
            raise ValueError(
                "No sheet named: " + ", ".join(missing) + ". Available: " + ", ".join(x[0] for x in listed)
            )
        strings = _strings(reader)
        styles = _styles(reader) if with_styles else []
        names = _names(reader) if with_layout else {}
        result, returned, matched = [], 0, 0
        for index, (name, state, part) in enumerate(listed):
            if wanted and name not in wanted:
                continue
            sheet, returned, matched = _read_sheet(
                reader, index, name, state, part, strings, styles, names,
                inside=inside, needle=needle, with_styles=with_styles,
                with_layout=with_layout, limit=limit, returned=returned, matched=matched,
            )
            result.append(sheet)
        return {
            "format": "xlsx",
            "sheets": result,
            "matched_cells": matched,
            "returned_cells": returned,
            "truncated": matched > returned,
            **({"defined_names": names[None]} if names.get(None) else {}),
        }
    finally:
        reader.z.close()
