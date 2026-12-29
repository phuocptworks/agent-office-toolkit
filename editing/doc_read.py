"""Đọc DOCX và PPTX: văn bản, bảng, tracked changes, comment, ghi chú, theo chỉ số của lệnh edit."""

import re
import posixpath
import zipfile

from lxml import etree as E

DEFAULT_LIMIT = 5000
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
DGM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
PARSER = E.XMLParser(resolve_entities=False, no_network=True, huge_tree=False)


def _span(text):
    """"10:40" hoặc "7" thành hàm kiểm chỉ số."""
    try:
        first, separator, last = str(text).partition(":")
        low, high = int(first), int(last if separator else first)
    except ValueError:
        low, high = 1, 0
    if not 1 <= low <= high:
        raise ValueError("range must look like 10:40 (block or slide numbers)")
    return lambda index: low <= index <= high


def _options(options):
    options = options or {}
    if options.get("sheets") or options.get("layout"):
        raise ValueError("--sheet and --layout apply to XLSX only")
    limit = options.get("limit", DEFAULT_LIMIT)
    if type(limit) is not int or limit < 1:
        raise ValueError("limit must be a positive integer")
    needle = options["find"].casefold() if options.get("find") else None
    inside = _span(options["range"]) if options.get("range") else None
    return needle, inside, limit, bool(options.get("styles"))


def _on(properties, tag):
    x = properties.find(W + tag) if properties is not None else None
    return x is not None and x.get(W + "val", "1") not in ("0", "false", "none")


class Word:
    def __init__(self, archive):
        self.z, self.names = archive, set(archive.namelist())
        self.rels = {}
        self.use_part("word/document.xml")
        self.styles = {}
        self.style_nodes = {}
        styles = self.part("word/styles.xml")
        for x in styles.iter(W + "style") if styles is not None else ():
            self.style_nodes[x.get(W + "styleId")] = x
            name = x.find(W + "name")
            self.styles[x.get(W + "styleId")] = name.get(W + "val") if name is not None else x.get(W + "styleId")

    def use_part(self, name):
        folder, base = posixpath.split(name)
        self.rels = {}
        rels = self.part(f"{folder}/_rels/{base}.rels")
        for x in rels if rels is not None else ():
            self.rels[x.get("Id")] = x.get("Target")

    def part(self, name):
        return E.fromstring(self.z.read(name), PARSER) if name in self.names else None

    def runs(self, element, deleted=False, link=None, change=None):
        """Yield (văn bản, rPr, link, thay đổi) theo thứ tự đọc; không vào text box."""
        for x in element.iterchildren(tag=E.Element):
            if x.tag in (W + "ins", W + "moveTo", W + "del", W + "moveFrom"):
                yield from self.runs(x, deleted, link, x)
            elif x.tag == W + "hyperlink":
                target = ((self.rels.get(x.get(R + "id")) or "")
                          + ("#" + x.get(W + "anchor") if x.get(W + "anchor") else "")) or None
                yield from self.runs(x, deleted, target, change)
            elif x.tag == W + "r":
                text = "".join(
                    (t.text or "") if t.tag in (W + "t", W + "delText")
                    else "\t" if t.tag == W + "tab"
                    else "\n" if t.tag == W + "cr" or (t.tag == W + "br" and t.get(W + "type", "textWrapping") == "textWrapping")
                    else "-" if t.tag == W + "noBreakHyphen"
                    else f"[^{t.get(W + 'id')}]" if t.tag in (W + "footnoteReference", W + "endnoteReference")
                    else ""
                    for t in x.iterchildren(tag=E.Element)
                )
                if text:
                    yield text, x.find(W + "rPr"), link, change
            elif x.tag in (W + "smartTag", W + "sdt", W + "sdtContent", W + "fldSimple"):
                yield from self.runs(x, deleted, link, change)

    def heading_level(self, properties):
        """Ưu tiên outlineLevel, rồi lần chuỗi basedOn; không đoán theo ngôn ngữ."""
        seen = set()
        while properties is not None:
            outline = properties.find(W + "outlineLvl")
            if outline is not None:
                value = int(outline.get(W + "val", 9))
                return value + 1 if 0 <= value < 9 else None
            style = properties.find(W + "pStyle")
            if style is None:
                style = properties.find(W + "basedOn")
            key = style.get(W + "val") if style is not None else None
            if not key or key in seen:
                return None
            seen.add(key)
            node = self.style_nodes.get(key)
            # ID HeadingN vẫn ổn định khi tên hiển thị được bản địa hóa.
            match = re.fullmatch(r"Heading([1-9])", key, re.I)
            if match:
                return int(match[1])
            display = self.styles.get(key, "")
            match = re.fullmatch(r"(?:heading|titre|überschrift|tiêu đề|encabezado|заголовок)\s*([1-9])", display, re.I)
            if match:
                return int(match[1])
            if node is None:
                return None
            parent = node.find(W + "basedOn")
            properties = node.find(W + "pPr")
            if properties is None:
                properties = E.Element(W + "pPr")
            if parent is not None:
                properties = E.fromstring(E.tostring(properties))
                properties.append(E.fromstring(E.tostring(parent)))
        return None

    def paragraph(self, p, styled=False):
        """Văn bản hiện hành của đoạn, kèm phần chèn/xóa đang chờ duyệt."""
        entry, text, changes, rich = {}, [], [], []
        properties = p.find(W + "pPr")
        level = self.heading_level(properties)
        if level is not None:
            entry["heading_level"] = level
        if properties is not None:
            style = properties.find(W + "pStyle")
            if style is not None:
                entry["style"] = self.styles.get(style.get(W + "val"), style.get(W + "val"))
            number = properties.find(W + "numPr")
            if number is not None:
                level = number.find(W + "ilvl")
                entry["list_level"] = int(level.get(W + "val", 0)) if level is not None else 0
        for value, look, link, change in self.runs(p):
            removed = change is not None and change.tag in (W + "del", W + "moveFrom")
            if change is not None:
                kind = "delete" if removed else "insert"
                author, date = change.get(W + "author"), change.get(W + "date")
                last = changes[-1] if changes else None
                if last and (last["type"], last["author"], last["date"]) == (kind, author, date) and last["_x"] is change:
                    last["text"] += value
                else:
                    changes.append({"type": kind, "author": author, "date": date, "text": value, "_x": change})
            if removed:
                continue
            text.append(value)
            if styled:
                rich.append(({**self.look(look), **({"link": link} if link else {})}, value))
        entry["text"] = "".join(text)
        if changes:
            entry["changes"] = [{k: v for k, v in c.items() if k != "_x"} for c in changes]
        merged = []
        for look, value in rich:
            if merged and merged[-1][0] == look:
                merged[-1] = look, merged[-1][1] + value
            else:
                merged.append((look, value))
        if styled and merged:
            entry["runs"] = [{**look, "text": value} for look, value in merged]
        # Bản Fallback lặp lại nội dung của Choice nên bỏ qua; text box lồng nhau được trích đệ quy qua fragment.
        def _direct_box(node):
            for anc in node.iterancestors():
                if anc is p:
                    return True
                if anc.tag == W + "txbxContent":
                    return False
            return True

        skip = {MC + "Fallback", W + "del", W + "moveFrom"}
        extra = [x for x in p.iter(W + "txbxContent", WP + "docPr")
                 if not any(a.tag in skip for a in x.iterancestors())]
        box_parts = [self.fragment(x) for x in extra if x.tag == W + "txbxContent" and _direct_box(x)]
        boxes = [f["text"] for f in box_parts if f["text"]]
        if boxes:
            entry["text_boxes"] = boxes
        box_changes = [c for f in box_parts for c in f.get("changes", ())]
        if box_changes:
            entry.setdefault("changes", []).extend(box_changes)
        images = [x.get("descr") or x.get("name") or "" for x in extra if x.tag == WP + "docPr"]
        if images:
            entry["drawings"] = images
        return entry

    def look(self, properties):
        """Chỉ định dạng đặt trực tiếp trên run; định dạng từ style không tính."""
        if properties is None:
            return {}
        result = {k: True for k, tag in (("bold", "b"), ("italic", "i"), ("strike", "strike"), ("underline", "u"))
                  if _on(properties, tag)}
        for key, tag, name in (("color", "color", "val"), ("highlight", "highlight", "val"), ("fill", "shd", "fill")):
            x = properties.find(W + tag)
            if x is not None and x.get(W + name) not in (None, "auto", "none"):
                result[key] = x.get(W + name)
        return result

    def fragment(self, element, styled=False):
        parts, changes, drawings, runs = [], [], [], []
        for p in self.paragraphs(element):
            e = self.paragraph(p, styled)
            for index, t in enumerate((e["text"], *e.get("text_boxes", ()))):
                if t:
                    if styled:
                        if parts:
                            runs.append({"text": "\n"})
                        runs.extend(e.get("runs", ()) if index == 0 else [{"text": t}])
                    parts.append(t)
            changes.extend(e.get("changes", ()))
            drawings.extend(e.get("drawings", ()))
        entry = {"text": "\n".join(parts)}
        if runs:
            entry["runs"] = runs
        if changes:
            entry["changes"] = changes
        if drawings:
            entry["drawings"] = drawings
        return entry

    def plain(self, element):
        return self.fragment(element)["text"]

    @staticmethod
    def paragraphs(element):
        """Đoạn thuộc phần tử này, không gồm đoạn nằm trong text box."""
        for p in element.iter(W + "p"):
            for ancestor in p.iterancestors():
                if ancestor is element:
                    yield p
                    break
                if ancestor.tag == W + "txbxContent":
                    break

    def table(self, tbl, styled):
        rows, changes, row_changes = [], [], []
        for row in self.children(tbl, "tr"):
            cells, r_changes = [], []
            for cell in self.children(row, "tc"):
                properties = cell.find(W + "tcPr")
                merge = properties.find(W + "vMerge") if properties is not None else None
                entries = [self.paragraph(p, styled) for p in self.paragraphs(cell)]
                for entry in entries:
                    r_changes += entry.get("changes", [])
                text = "\n".join(e["text"] for e in entries)
                span = properties.find(W + "gridSpan") if properties is not None else None
                item = {"text": text}
                if span is not None:
                    item["columns"] = int(span.get(W + "val"))
                if merge is not None and merge.get(W + "val") != "restart":
                    item["merged_above"] = True
                boxes = [b for e in entries for b in e.get("text_boxes", ())]
                if boxes:
                    item["text_boxes"] = boxes
                drawings = [d for e in entries for d in e.get("drawings", ())]
                if drawings:
                    item["drawings"] = drawings
                if styled:
                    shade = properties.find(W + "shd") if properties is not None else None
                    if shade is not None and shade.get(W + "fill") not in (None, "auto"):
                        item["fill"] = shade.get(W + "fill")
                    runs = []
                    for i, e in enumerate(entries):
                        if i:
                            runs.append({"text": "\n"})
                        runs.extend(e.get("runs", []))
                    if runs:
                        item["runs"] = runs
                cells.append(item if len(item) > 1 else text)
            rows.append(cells)
            changes.extend(r_changes)
            row_changes.append(r_changes)
        return rows, changes, row_changes

    def children(self, element, tag):
        """Con trực tiếp, đi xuyên content control."""
        for x in element.iterchildren(tag=E.Element):
            if x.tag == W + tag:
                yield x
            elif x.tag in (W + "sdt", W + "sdtContent"):
                yield from self.children(x, tag)

    def body(self, element, control=False):
        for x in element.iterchildren(tag=E.Element):
            if x.tag in (W + "p", W + "tbl"):
                yield x, control
            elif x.tag in (W + "sdt", W + "sdtContent"):
                yield from self.body(x, True)

    def notes(self, part, tag, with_author=False, styled=False):
        self.use_part(part)
        root = self.part(part)
        for x in root.iter(W + tag) if root is not None else ():
            if x.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
                continue
            entry = {"id": x.get(W + "id"), **self.fragment(x, styled)}
            if with_author:
                entry.update(author=x.get(W + "author"), date=x.get(W + "date"))
            yield entry

    def anchors(self, root):
        """Đoạn văn bản mà mỗi comment gắn vào."""
        active, result = {}, {}
        for x in root.iter(W + "commentRangeStart", W + "commentRangeEnd", W + "t", W + "delText"):
            if any(a.tag == MC + "Fallback" for a in x.iterancestors()):
                continue
            if x.tag == W + "commentRangeStart":
                active[x.get(W + "id")] = []
            elif x.tag == W + "commentRangeEnd":
                result[x.get(W + "id")] = "".join(active.pop(x.get(W + "id"), []))
            else:
                for texts in active.values():
                    texts.append(x.text or "")
        return result


def _cell_text(cell):
    return cell["text"] if isinstance(cell, dict) else cell


def _cell_texts(cell):
    if isinstance(cell, dict):
        return [cell.get("text", ""), *cell.get("text_boxes", ())]
    return [cell]


def _word_markup(root, part):
    """Giữ mã field và vị trí marker, kể cả field rỗng hoặc qua nhiều đoạn."""
    bookmarks, fields, active, simple = [], [], [], {}
    paragraph, offset, count, positions = 0, 0, 0, []
    walk = E.iterwalk(root, events=("start", "end"))
    for event, x in walk:
        if event == "end":
            if x in simple:
                simple.pop(x)["end"] = {"paragraph": paragraph, "offset": offset}
            if x.tag == W + "p":
                paragraph, offset = positions.pop()
            continue
        if x.tag == MC + "Fallback":
            walk.skip_subtree()
            continue
        if x.tag == W + "p":
            positions.append((paragraph, offset))
            # Dùng thứ tự XML của mọi paragraph, gồm cả bảng và text box.
            count += 1
            paragraph, offset = count, 0
        at = {"paragraph": paragraph, "offset": offset}
        if x.tag in (W + "bookmarkStart", W + "bookmarkEnd"):
            bookmarks.append({"part": part, **at, "type": "start" if x.tag == W + "bookmarkStart" else "end",
                              "id": x.get(W + "id"), "name": x.get(W + "name")})
        elif x.tag == W + "fldSimple" or (x.tag == W + "fldChar" and x.get(W + "fldCharType") == "begin"):
            field = {"part": part, **at, "type": "simple" if x.tag == W + "fldSimple" else "complex",
                     "instruction": x.get(W + "instr", ""),
                     "dirty": x.get(W + "dirty", "false") in ("true", "1", "on"),
                     "locked": x.get(W + "fldLock", "false") in ("true", "1", "on")}
            fields.append(field)
            if x.tag == W + "fldSimple":
                simple[x] = field
            else:
                active.append(field)
        elif x.tag == W + "instrText":
            if active:
                active[-1]["instruction"] += x.text or ""
            else:
                fields.append({"part": part, **at, "type": "orphan_instruction", "instruction": x.text or ""})
        elif x.tag == W + "fldChar":
            kind = x.get(W + "fldCharType")
            if active and kind == "separate":
                active[-1]["separate"] = at
            elif active and kind == "end":
                active.pop()["end"] = at
            else:
                fields.append({"part": part, **at, "type": kind})
        elif x.tag == W + "t":
            offset += len(x.text or "")
        elif x.tag in (W + "tab", W + "cr", W + "noBreakHyphen") or (
                x.tag == W + "br" and x.get(W + "type", "textWrapping") == "textWrapping"):
            offset += 1
    names = {b["id"]: b["name"] for b in bookmarks if b["type"] == "start"}
    for marker in bookmarks:
        if marker["type"] == "end":
            marker["name"] = names.get(marker["id"])
    return bookmarks, fields


def read_docx(source, options=None):
    needle, inside, limit, styled = _options(options)
    with zipfile.ZipFile(source) as archive:
        word = Word(archive)
        root = word.part("word/document.xml")
        bookmarks, fields = _word_markup(root, "word/document.xml")
        for name in sorted(word.names):
            if name.startswith(("word/header", "word/footer", "word/footnotes", "word/endnotes", "word/comments")) and name.endswith(".xml"):
                b, f = _word_markup(word.part(name), name)
                bookmarks.extend(b)
                fields.extend(f)
        blocks, matched, block, paragraph, table = [], 0, 0, 0, 0
        for x, control in word.body(root.find(W + "body")):
            entry = {}
            if control:
                # Lệnh edit không đánh số nội dung trong content control.
                entry["content_control"] = True
                entry["after_block"] = block
            else:
                block += 1
                entry["block"] = block
            if x.tag == W + "p":
                if not control:
                    paragraph += 1
                    entry["paragraph"] = paragraph
                entry.update(word.paragraph(x, styled))
                haystack = [entry["text"], *entry.get("text_boxes", []), *(c["text"] for c in entry.get("changes", []))]
                hit = any(entry.get(k) for k in ("text", "text_boxes", "drawings", "changes"))
            else:
                if not control:
                    table += 1
                    entry["table"] = table
                rows, changes, row_changes = word.table(x, styled)
                haystack = [t for row in rows for c in row for t in _cell_texts(c)] + [c["text"] for c in changes]
                hit = True
                if needle:
                    kept = [(i, row) for i, (row, rc) in enumerate(zip(rows, row_changes), 1)
                            if any(needle in t.casefold() for c in row for t in _cell_texts(c))
                            or any(needle in c["text"].casefold() for c in rc)]
                    entry["row_numbers"] = [i for i, _ in kept]
                    entry["total_rows"], rows = len(rows), [row for _, row in kept]
                entry["rows"] = rows
                if changes:
                    entry["changes"] = changes
            if not hit or (inside and not inside(block or 1)):
                continue
            if needle and not any(needle in text.casefold() for text in haystack):
                continue
            matched += 1
            if len(blocks) < limit:
                blocks.append(entry)
        anchors = word.anchors(root)
        comments = [{**c, "on": anchors.get(c["id"], "")} for c in word.notes("word/comments.xml", "comment", True, styled)]
        extra = {}
        for kind in ("headers", "footers"):
            items = []
            for name in sorted(word.names):
                if name.startswith("word/" + kind[:-1]) and name.endswith(".xml"):
                    word.use_part(name)
                    part_data = word.fragment(word.part(name), styled)
                    if any(part_data.get(k) for k in ("text", "changes", "drawings")):
                        items.append({"part": posixpath.basename(name), **part_data})
            extra[kind] = items
        return {
            "format": "docx", "blocks": blocks, "matched_blocks": matched, "truncated": matched > len(blocks),
            "total_blocks": block, "comments": comments, **extra,
            "bookmarks": bookmarks, "fields": fields,
            "footnotes": list(word.notes("word/footnotes.xml", "footnote", styled=styled)),
            "endnotes": list(word.notes("word/endnotes.xml", "endnote", styled=styled)),
        }


def _frame(frame, styled):
    result = []
    for p in frame.paragraphs:
        item = {"text": p.text}
        if p.level:
            item["level"] = p.level
        if styled:
            runs = []
            for r in p.runs:
                look = {k: True for k in ("bold", "italic", "underline") if getattr(r.font, k)}
                color = r._r.find(f"{A}rPr/{A}solidFill/{A}srgbClr")
                if color is not None:
                    look["color"] = color.get("val")
                if r.font.size:
                    look["size_pt"] = r.font.size.pt
                runs.append({**look, "text": r.text})
            if any(len(r) > 1 for r in runs):
                item["runs"] = runs
        result.append(item if len(item) > 1 else p.text)
    return result


def _smartart(shape, slide_part):
    if slide_part is None:
        return []
    rel_ids = shape._element.find(f".//{DGM}relIds")
    if rel_ids is None:
        return []
    rid = rel_ids.get(R + "dm")
    rel = slide_part.rels.get(rid) if rid else None
    if rel is None or rel.is_external:
        return []
    root = E.fromstring(rel.target_part.blob, PARSER)
    texts = []
    for box in root.iter(DGM + "t"):
        lines = ["".join(t.text or "" for t in p.iter(A + "t")) for p in box.iter(A + "p")]
        joined = "\n".join(line for line in lines if line)
        if joined:
            texts.append(joined)
    if not texts:
        for p in root.iter(A + "p"):
            line = "".join(t.text or "" for t in p.iter(A + "t"))
            if line:
                texts.append(line)
    return texts


def _pptx_authors(deck):
    authors = {}
    for rel in deck.part.rels.values():
        if rel.is_external or not rel.reltype.endswith(("/commentAuthors", "/authors")):
            continue
        root = E.fromstring(rel.target_part.blob, PARSER)
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            if E.QName(el).localname in ("cmAuthor", "author") and el.get("id") is not None and el.get("name"):
                authors[el.get("id")] = el.get("name")
    return authors


def _slide_comments(slide, authors):
    result = []
    for rel in slide.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/comments"):
            continue
        root = E.fromstring(rel.target_part.blob, PARSER)
        for cm in root.iter():
            if not isinstance(cm.tag, str) or E.QName(cm).localname != "cm":
                continue
            legacy = cm.find(P + "text")
            if legacy is not None:
                text = legacy.text or ""
            else:
                lines = ["".join(t.text or "" for t in p.iter(A + "t")) for p in cm.iter(A + "p")]
                text = "\n".join(line for line in lines if line)
            item = {
                "author": authors.get(cm.get("authorId")),
                "date": cm.get("dt") or cm.get("created"),
                "text": text,
            }
            if cm.get("status"):
                item["status"] = cm.get("status")
            result.append(item)
    return result


def _shape(shape, styled, slide_part=None):
    entry = {"name": shape.name}
    if shape.is_placeholder:
        entry["placeholder"] = str(shape.placeholder_format.type).split(" ")[0]
    if styled and shape.left is not None and shape.width is not None:
        entry["box"] = [round(v / 914400, 2) for v in (shape.left, shape.top, shape.width, shape.height)]
    if shape.has_text_frame and shape.text_frame.text:
        entry["paragraphs"] = _frame(shape.text_frame, styled)
    if getattr(shape, "has_table", False) and shape.has_table:
        entry["rows"] = [[c.text for c in row.cells] for row in shape.table.rows]
    if getattr(shape, "has_chart", False) and shape.has_chart:
        chart = shape.chart
        entry["chart"] = {"type": str(chart.chart_type).split(" ")[0],
                          "title": chart.chart_title.text_frame.text
                          if chart.has_title and chart.chart_title.has_text_frame else None,
                          "series": [{"name": s.name, "values": list(s.values)} for p in chart.plots for s in p.series]}
        try:
            entry["chart"]["categories"] = [str(c) for c in chart.plots[0].categories]
        except (AttributeError, IndexError, ValueError):
            pass
    smartart = _smartart(shape, slide_part)
    if smartart:
        entry["smartart"] = smartart
    if hasattr(shape, "shapes"):
        entry["group"] = [_shape(x, styled, slide_part) for x in shape.shapes]
    return entry


def _strings(value):
    """Mọi chuỗi nội dung trong một shape, để tìm và so sánh."""
    if isinstance(value, str):
        yield value
    elif isinstance(value, dict):
        for key in ("paragraphs", "rows", "chart", "smartart", "group", "text", "title", "categories", "series"):
            yield from _strings(value.get(key))
        if "values" in value:
            yield value["name"] or ""
            yield " ".join(map(str, value["values"]))
    elif isinstance(value, (list, tuple)):
        for item in value:
            yield from _strings(item)


def read_pptx(source, options=None):
    from pptx import Presentation

    needle, inside, limit, styled = _options(options)
    slides, matched = [], 0
    deck = Presentation(source)
    authors = _pptx_authors(deck)
    for index, slide in enumerate(deck.slides, 1):
        if inside and not inside(index):
            continue
        shapes = [{"shape": i, **_shape(s, styled, slide.part)} for i, s in enumerate(slide.shapes, 1)]
        notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        comments = _slide_comments(slide, authors)
        entry = {"slide": index, "layout": slide.slide_layout.name, "shapes": shapes}
        if slide._element.get("show") == "0":
            entry["hidden"] = True
        if notes is not None and notes.text:
            entry["notes"] = notes.text
        if comments:
            entry["comments"] = comments
        if needle:
            entry["shapes"] = [s for s in shapes if any(needle in t.casefold() for t in _strings(s))]
            has_note = needle in entry.get("notes", "").casefold()
            has_comment = any(needle in c.get("text", "").casefold() for c in comments)
            if not entry["shapes"] and not has_note and not has_comment:
                continue
        matched += 1
        if len(slides) < limit:
            slides.append(entry)
    return {"format": "pptx", "slides": slides, "matched_slides": matched, "truncated": matched > len(slides),
            "total_slides": len(deck.slides)}
