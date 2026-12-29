"""So hai file Office cùng định dạng, trả danh sách khác biệt về nội dung."""

import difflib
import json
import re
import zipfile
from bisect import bisect_left
from collections import Counter
from pathlib import Path

from .doc_read import E, MC, W, Word, read_docx, read_pptx

EVERYTHING = 10**9


def _links(runs):
    out, prev, offset = [], None, 0
    for run in runs or ():
        url = run.get("link")
        if url:
            if prev == url:
                out[-1] = (out[-1][0], out[-1][1] + run.get("text", ""), url)
            else:
                out.append((offset, run.get("text", ""), url))
        prev = url
        offset += len(run.get("text", ""))
    return tuple(out)


def _change_key(change):
    return ("change", change.get("type"), change.get("author"), change.get("date"), change.get("text"))


def _docx_cell(cell):
    if not isinstance(cell, dict):
        return (cell, None, False, (), (), ()), cell
    links = _links(cell.get("runs"))
    boxes = tuple(cell.get("text_boxes", ()))
    drawings = tuple(cell.get("drawings", ()))
    key = (cell.get("text", ""), cell.get("columns"), bool(cell.get("merged_above")), links, boxes, drawings)
    disp = {"text": cell.get("text", "")}
    if cell.get("columns") is not None:
        disp["columns"] = cell["columns"]
    if cell.get("merged_above"):
        disp["merged_above"] = True
    if links:
        disp["links"] = [{"offset": o, "text": t, "url": u} for o, t, u in links]
    if boxes:
        disp["text_boxes"] = list(boxes)
    if drawings:
        disp["drawings"] = list(drawings)
    return key, disp if len(disp) > 1 else disp["text"]


_TOC_PAGE = re.compile(r"\t\d+$")


def _markup_context(path, parts):
    """Dùng đúng thứ tự XML của marker, kể cả đoạn trong bảng/text box."""
    contexts = {}
    with zipfile.ZipFile(path) as archive:
        word = Word(archive)
        for part in parts:
            root = word.part(part)
            word.use_part(part)
            sections, headings = {}, []
            if part == "word/document.xml":
                for block, _ in word.body(root.find(W + "body")):
                    if block.tag == W + "p":
                        entry = word.paragraph(block, True)
                        level = entry.get("heading_level")
                        if level and any(entry.get(k) for k in ("text", "text_boxes", "drawings", "changes")):
                            headings = [(n, t) for n, t in headings if n < level]
                            headings.append((level, entry["text"]))
                    section = " > ".join(t for _, t in headings)
                    for p in block.iter(W + "p"):
                        sections[p] = section
            number = 0
            walk = E.iterwalk(root, events=("start",))
            for _, node in walk:
                if node.tag == MC + "Fallback":
                    walk.skip_subtree()
                elif node.tag == W + "p":
                    number += 1
                    # Số trang mục lục đổi theo độ dài tài liệu, không phải marker chuyển chỗ.
                    contexts[part, number] = (_TOC_PAGE.sub("", word.paragraph(node)["text"]), sections.get(node, ""))
    return contexts


def _docx_channels(path):
    data = read_docx(path, {"limit": EVERYTHING, "styles": True})
    body, headings = [], []
    for entry in data["blocks"]:
        place = {k: entry[k] for k in ("block", "table", "content_control", "after_block") if k in entry}
        level = entry.get("heading_level")
        if level:
            headings = [(n, text) for n, text in headings if n < level]
            headings.append((level, entry["text"]))
        if headings:
            place["section"] = " > ".join(text for _, text in headings)
        if "rows" in entry:
            for number, row in enumerate(entry["rows"], 1):
                cells = [_docx_cell(c) for c in row]
                body.append((("row", tuple(k for k, _ in cells)), [d for _, d in cells], {**place, "row": number}))
        else:
            links = _links(entry.get("runs"))
            if entry["text"] or links:
                key = ("p", entry["text"], links) if links else ("p", entry["text"])
                disp = ({"text": entry["text"], "links": [{"offset": o, "text": t, "url": u} for o, t, u in links]}
                        if links else entry["text"])
                body.append((key, disp, place))
            for box in entry.get("text_boxes", ()):
                if box:
                    body.append((("text_box", box), box, place))
            for drawing in entry.get("drawings", ()):
                body.append((("drawing", drawing), {"drawing": drawing}, place))
        for change in entry.get("changes", ()):
            body.append((_change_key(change), change, place))

    def note_unit(item, place):
        changes = tuple(_change_key(c) for c in item.get("changes", ()))
        drawings = tuple(item.get("drawings", ()))
        key = (item.get("text", ""), item.get("author"), item.get("date"), item.get("on"), changes, drawings, _links(item.get("runs")))
        disp = {k: item[k] for k in ("text", "author", "date", "on", "changes", "drawings", "runs") if item.get(k)}
        return key, disp["text"] if list(disp) == ["text"] else disp, place

    channels = {"body": body}
    contexts = _markup_context(path, {e["part"] for kind in ("bookmarks", "fields") for e in data[kind]})
    for kind in ("bookmarks", "fields"):
        channels[kind] = []
        for entry in data[kind]:
            # ID bookmark chỉ nối hai marker; đổi ID không đổi nội dung.
            def semantic_at(value):
                if not isinstance(value, dict):
                    return value
                return {k: (contexts.get((entry["part"], v), ("", ""))[0] if k == "paragraph"
                            else semantic_at(v)) for k, v in value.items() if k != "id"}
            semantic = semantic_at(entry)
            place = {k: entry[k] for k in ("part", "paragraph", "offset")}
            section = contexts.get((entry["part"], entry["paragraph"]), ("", ""))[1]
            if section:
                place["section"] = section
            channels[kind].append((json.dumps(semantic, sort_keys=True), {kind[:-1]: entry},
                                   place))
    for kind in ("headers", "footers"):
        channels[kind] = {item["part"]: note_unit(item, {"part": item["part"]}) for item in data[kind]}
    for kind in ("footnotes", "endnotes", "comments"):
        channels[kind] = [note_unit(item, {kind[:-1]: item["id"]}) for item in data[kind]]
    return channels


def _diff_units(old, new):
    old_keys, new_keys = [k for k, _, _ in old], [k for k, _, _ in new]
    start = 0
    while start < min(len(old), len(new)) and old_keys[start] == new_keys[start]:
        start += 1
    old_end, new_end = len(old), len(new)
    while old_end > start and new_end > start and old_keys[old_end - 1] == new_keys[new_end - 1]:
        old_end -= 1
        new_end -= 1
    # Tránh ma trận so khớp bình phương cho hàng nghìn đoạn lặp không đổi.
    match = difflib.SequenceMatcher(None, old_keys[start:old_end], new_keys[start:new_end], autojunk=False)
    for kind, a, b, c, d in match.get_opcodes():
        a, b, c, d = a + start, b + start, c + start, d + start
        if kind == "equal":
            continue
        for i in range(max(b - a, d - c)):
            before = old[a + i] if a + i < b else None
            after = new[c + i] if c + i < d else None
            yield {
                "type": "changed" if before and after else "removed" if before else "added",
                **({"old_at": before[2], "old": before[1]} if before else {}),
                **({"new_at": after[2], "new": after[1]} if after else {}),
            }


def _docx_diff(old, new):
    old, new = _docx_channels(old), _docx_channels(new)
    yield from _diff_units(old["body"], new["body"])
    for kind in ("headers", "footers"):
        a_map, b_map = old[kind], new[kind]
        for part in [*a_map, *(p for p in b_map if p not in a_map)]:
            before, after = a_map.get(part), b_map.get(part)
            if before and after and before[0] == after[0]:
                continue
            yield {
                "type": "changed" if before and after else "removed" if before else "added",
                **({"old_at": before[2], "old": before[1]} if before else {}),
                **({"new_at": after[2], "new": after[1]} if after else {}),
            }
    for kind in ("footnotes", "endnotes", "comments", "bookmarks", "fields"):
        yield from _diff_units(old[kind], new[kind])


def _pptx_shape_units(shape, place):
    for p in shape.get("paragraphs", ()):
        text = p["text"] if isinstance(p, dict) else p
        if text:
            yield ("p", text), text, place
    for number, row in enumerate(shape.get("rows", ()), 1):
        yield ("row", tuple(row)), list(row), {**place, "row": number}
    if "chart" in shape:
        chart = shape["chart"]
        key = (
            "chart",
            chart.get("type"),
            chart.get("title"),
            tuple(chart.get("categories") or ()),
            tuple((s.get("name"), tuple(s.get("values") or ())) for s in chart.get("series") or ()),
        )
        yield key, chart, place
    if shape.get("smartart"):
        yield ("smartart", tuple(shape["smartart"])), list(shape["smartart"]), place
    for sub in shape.get("group", ()):
        yield from _pptx_shape_units(sub, place)


def _pptx_slides(path):
    slides = []
    for slide in read_pptx(path, {"limit": EVERYTHING})["slides"]:
        body = [u for shape in slide["shapes"]
                for u in _pptx_shape_units(shape, {"slide": slide["slide"], "shape": shape["shape"]})]
        comments = [
            (("comment", c.get("author"), c.get("date"), c.get("text"), c.get("status")), c,
             {"slide": slide["slide"], "comment": i})
            for i, c in enumerate(slide.get("comments", ()), 1)
        ]
        notes = slide.get("notes") or ""
        hidden = bool(slide.get("hidden"))
        sig = (tuple(k for k, _, _ in body), notes, hidden, tuple(k for k, _, _ in comments))
        slides.append({"slide": slide["slide"], "body": body, "notes": notes, "hidden": hidden,
                       "comments": comments, "sig": sig})
    return slides


def _slide_summary(slide):
    summary = {}
    if slide["hidden"]:
        summary["hidden"] = True
    if slide["body"]:
        summary["items"] = [disp for _, disp, _ in slide["body"]]
    if slide["notes"]:
        summary["notes"] = slide["notes"]
    if slide["comments"]:
        summary["comments"] = [disp for _, disp, _ in slide["comments"]]
    return summary


def _pptx_diff(old, new):
    old, new = _pptx_slides(old), _pptx_slides(new)
    match = difflib.SequenceMatcher(None, [s["sig"] for s in old], [s["sig"] for s in new], autojunk=False)
    for kind, a, b, c, d in match.get_opcodes():
        if kind == "equal":
            continue
        common = min(b - a, d - c)
        for i in range(common):
            before, after = old[a + i], new[c + i]
            if before["hidden"] != after["hidden"]:
                yield {"type": "hidden_changed", "old_at": {"slide": before["slide"]},
                       "new_at": {"slide": after["slide"]}, "old": before["hidden"], "new": after["hidden"]}
            yield from _diff_units(before["body"], after["body"])
            if before["notes"] != after["notes"]:
                yield {
                    "type": "changed" if before["notes"] and after["notes"] else "removed" if before["notes"] else "added",
                    **({"old_at": {"slide": before["slide"], "notes": True}, "old": before["notes"]} if before["notes"] else {}),
                    **({"new_at": {"slide": after["slide"], "notes": True}, "new": after["notes"]} if after["notes"] else {}),
                }
            yield from _diff_units(before["comments"], after["comments"])
        for before in old[a + common:b]:
            yield {"type": "slide_removed", "old_at": {"slide": before["slide"]}, "old": _slide_summary(before)}
        for after in new[c + common:d]:
            yield {"type": "slide_added", "new_at": {"slide": after["slide"]}, "new": _slide_summary(after)}


_MISSING = object()
EMPTY_STYLED_LIMIT = 100_000


def _diff_mapping(old_map, new_map, prefix, key_field, extra=None):
    extra = extra or {}
    for key in [*old_map, *(k for k in new_map if k not in old_map)]:
        a, b = old_map.get(key, _MISSING), new_map.get(key, _MISSING)
        if a == b:
            continue
        kind = f"{prefix}_removed" if b is _MISSING else f"{prefix}_added" if a is _MISSING else f"{prefix}_changed"
        yield {
            "type": kind,
            **extra,
            key_field: key,
            **({"old": a} if a is not _MISSING else {}),
            **({"new": b} if b is not _MISSING else {}),
        }


def _row_cells(cells):
    rows = {}
    for address, value in cells.items():
        col, row = re.fullmatch(r"([A-Z]+)([0-9]+)", address).groups()
        rows.setdefault(int(row), {})[col] = value
    return rows


def _row_pairs(before, after):
    """Mốc ô duy nhất + LIS O(n log n); chỉ ghép vùng nhỏ giữa các mốc."""
    old, new = sorted(before), sorted(after)
    def tokens(rows):
        return {r: {(col, json.dumps(v, sort_keys=True, ensure_ascii=False))
                    for col, cell in cells.items() for v in [
                        {k: v for k, v in cell.items() if k not in
                         {"style", "value", "shared_formula_from", "shared_formula"}}
                        if "formula" in cell or "shared_formula_from" in cell else
                        {k: v for k, v in cell.items() if k != "style"}]
                    if v and "formula" not in v}
                for r, cells in rows.items()}
    a, b = tokens(before), tokens(after)
    ca, cb = Counter(t for ts in a.values() for t in ts), Counter(t for ts in b.values() for t in ts)
    owners = {t: r for r, ts in b.items() for t in ts if cb[t] == 1}
    candidates = []
    for r in old:
        votes = Counter(owners[t] for t in a[r] if ca[t] == 1 and t in owners)
        if votes:
            ranked = votes.most_common(2)
            if len(ranked) == 1 or ranked[0][1] > ranked[1][1]:
                candidates.append((r, ranked[0][0]))
    # Một hàng mới không thể làm mốc cho hai hàng cũ.
    count = Counter(n for _, n in candidates)
    candidates = [(o, n) for o, n in candidates if count[n] == 1]
    tails, indices, previous = [], [], []
    for i, (_, n) in enumerate(candidates):
        j = bisect_left(tails, n)
        previous.append(indices[j - 1] if j else -1)
        if j == len(tails):
            tails.append(n); indices.append(i)
        else:
            tails[j], indices[j] = n, i
    anchors = []
    i = indices[-1] if indices else -1
    while i >= 0:
        anchors.append(candidates[i]); i = previous[i]
    anchors.reverse()
    if not old or not new:
        return [(r, None) for r in old] + [(None, r) for r in new]
    if len(anchors) < min(len(old), len(new)) * .2:
        if old == new and before == after:
            return list(zip(old, new))
        return None
    result, oi, ni = [], 0, 0
    for ar, br in anchors + [(None, None)]:
        ae = bisect_left(old, ar) if ar is not None else len(old)
        be = bisect_left(new, br) if br is not None else len(new)
        aa, bb = old[oi:ae], new[ni:be]
        if len(aa) == len(bb):
            result.extend(zip(aa, bb))
        elif not aa or not bb:
            result.extend((r, None) for r in aa)
            result.extend((None, r) for r in bb)
        else:
            # Đủ nhỏ mới xét mọi cặp; trường hợp mơ hồ quay về vị trí cả sheet.
            if max(len(aa), len(bb)) > 64:
                return None
            matches = []
            for r in aa:
                scores = [(len(a[r] & b[t]), t) for t in bb if a[r] & b[t]]
                scores.sort(reverse=True)
                if not scores or (len(scores) > 1 and scores[0][0] == scores[1][0]):
                    return None
                matches.append((r, scores[0][1]))
            if len({t for _, t in matches}) != len(matches) or matches != sorted(matches, key=lambda p: p[1]):
                return None
            used = {t for _, t in matches}
            result.extend(matches)
            result.extend((None, t) for t in bb if t not in used)
        if ar is not None:
            result.append((ar, br))
        oi, ni = ae + 1, be + 1
    return result


def _row_operations(pairs, sheet):
    """Tạo phép chèn/xóa cho helper tham chiếu cấu trúc hiện có."""
    operations, offset = [], 0
    for old, new in sorted(pairs, key=lambda p: p[0] if p[0] is not None else p[1] - .5):
        if old is None:
            continue
        if new is None:
            operations.append({"op": "delete_rows", "sheet": sheet, "index": old + offset, "count": 1})
            offset -= 1
        elif new - old != offset:
            delta = new - old - offset
            operations.append({"op": "insert_rows" if delta > 0 else "delete_rows", "sheet": sheet,
                               "index": old + offset, "count": abs(delta)})
            offset += delta
    last = max((b for a, b in pairs if a is not None and b is not None), default=0)
    for row in sorted(b for a, b in pairs if a is None and b > last):
        operations.append({"op": "insert_rows", "sheet": sheet, "index": row, "count": 1})
    return operations


def _mapped_formula(formula, sheet, operations):
    from .excel import map_validation_formula
    from .excel_ref import tokens
    from openpyxl.formula.tokenizer import TokenizerError
    original = formula
    if not operations:
        return formula
    try:
        owners = {sheet.casefold()}
        for token in tokens(formula):
            if token.type == "OPERAND" and token.subtype == "RANGE" and "!" in token.value:
                owner = token.value.rpartition("!")[0]
                owners.add((owner[1:-1].replace("''", "'") if owner.startswith("'") else owner).casefold())
        for owner in owners:
            for op in operations.get(owner, ()):
                formula = map_validation_formula(formula, sheet, op)
    except (ValueError, IndexError, TokenizerError):
        return original  # Cú pháp ngoài khả năng helper: giữ khác biệt, không giấu sửa thật.
    return formula


def _cell_difference(a, b, address, sheet, old_address, operations):
    normalized = dict(a) if a else a
    if normalized and operations:
        for field in ("formula", "shared_formula"):
            if field in normalized:
                normalized[field] = _mapped_formula(normalized[field], sheet, operations)
        if normalized.get("shared_formula_from"):
            from .excel import map_reference
            ref = normalized["shared_formula_from"]
            for op in operations.get(sheet.casefold(), ()):
                mapped = map_reference(ref, op)
                ref = mapped[0] if mapped else ref
            normalized["shared_formula_from"] = ref
    if normalized == b:
        return None
    keys = [k for k in {**(a or {}), **(b or {})}
            if (normalized or {}).get(k, _MISSING) != (b or {}).get(k, _MISSING)]
    kind = "added" if a is None else "removed" if b is None else "changed"
    if kind == "changed" and keys == ["value"] and ("formula" in a or "shared_formula_from" in a):
        kind = "recalculated"
    return {"type": kind, "sheet": sheet, "cell": address,
            **({"old_cell": old_address} if old_address and old_address != address else {}),
            **({"old": {k: a.get(k) for k in keys}} if a else {}),
            **({"new": {k: b.get(k) for k in keys}} if b else {})}


def _cells(old, new, styles, flags=None, by_position=False):
    from .excel_read import Reader, _names, _read_sheet, _strings, _styles

    def content(cell, masters):
        kept = {k: v for k, v in cell.items() if k != "cell"}
        if "shared_formula_from" in kept:
            kept["shared_formula"] = masters.get(kept["shared_formula_from"])
        return kept

    old_reader, new_reader = Reader(old), Reader(new)
    all_operations, formulas = {}, []
    try:
        old_sheets = {name: (i, state, part) for i, (name, state, part) in enumerate(old_reader.sheets())}
        new_sheets = {name: (i, state, part) for i, (name, state, part) in enumerate(new_reader.sheets())}
        old_names, new_names = _names(old_reader), _names(new_reader)
        yield from _diff_mapping(old_names.get(None, {}), new_names.get(None, {}), "defined_name", "name")
        old_strings, new_strings = _strings(old_reader), _strings(new_reader)
        old_styles = _styles(old_reader) if styles else []
        new_styles = _styles(new_reader) if styles else []
        empty_limit = EMPTY_STYLED_LIMIT if styles else 0
        for name in [*old_sheets, *(n for n in new_sheets if n not in old_sheets)]:
            if name not in new_sheets or name not in old_sheets:
                yield {"type": "sheet_removed" if name in old_sheets else "sheet_added", "sheet": name}
                continue
            oi, ostate, opart = old_sheets[name]
            ni, nstate, npart = new_sheets[name]
            old_sheet, _, _ = _read_sheet(
                old_reader, oi, name, ostate, opart, old_strings, old_styles, {},
                with_styles=styles, with_meta=True, empty_styled_limit=empty_limit, limit=EVERYTHING,
            )
            new_sheet, _, _ = _read_sheet(
                new_reader, ni, name, nstate, npart, new_strings, new_styles, {},
                with_styles=styles, with_meta=True, empty_styled_limit=empty_limit, limit=EVERYTHING,
            )
            if flags is not None and (old_sheet.get("styled_empty_truncated") or new_sheet.get("styled_empty_truncated")):
                flags["truncated"] = True
            old_masters = {c["cell"]: c["formula"] for c in old_sheet["cells"] if "formula" in c}
            new_masters = {c["cell"]: c["formula"] for c in new_sheet["cells"] if "formula" in c}
            before = {c["cell"]: content(c, old_masters) for c in old_sheet["cells"]}
            after = {c["cell"]: content(c, new_masters) for c in new_sheet["cells"]}
            rows_old, rows_new = _row_cells(before), _row_cells(after)
            pairs = None if by_position or old_sheet.get("styled_empty_truncated") or new_sheet.get("styled_empty_truncated") else _row_pairs(rows_old, rows_new)
            if pairs is None and not by_position and flags is not None:
                flags.setdefault("alignment_fallbacks", []).append({"sheet": name, "reason": "ambiguous row content; compared by position"})
            row_map = {a: b for a, b in pairs or () if a is not None and b is not None}
            operations = _row_operations(pairs, name) if pairs is not None else []
            if len(operations) > 64:
                pairs, row_map, operations = None, {}, []
                if flags is not None:
                    flags.setdefault("alignment_fallbacks", []).append({"sheet": name, "reason": "too many structural edits; compared by position"})
            if operations:
                all_operations[name.casefold()] = operations
            def address_map(address):
                from .excel import map_reference
                try:
                    for op in operations:
                        refs = map_reference(address, op)
                        if not refs:
                            return address
                        address = refs[0]
                except ValueError:
                    pass
                return address
            for key in ("state", "merged"):
                original = old_sheet[key]
                normalized = [address_map(r) for r in original] if key == "merged" else original
                if normalized != new_sheet[key]:
                    yield {"type": key + "_changed", "sheet": name, "old": original, "new": new_sheet[key]}
            yield from _diff_mapping(old_names.get(oi, {}), new_names.get(ni, {}), "defined_name", "name", {"sheet": name})
            for field, prefix in (("comments", "comment"), ("hyperlinks", "hyperlink")):
                def meta(sheet):
                    return {c["cell"]: ({"author": c.get("author"), "text": c.get("text")} if field == "comments" else c.get("target"))
                            for c in sheet.get(field, ())}
                a_meta, b_meta = meta(old_sheet), meta(new_sheet)
                yield from _diff_mapping({address_map(k): v for k, v in a_meta.items()}, b_meta,
                                         prefix, "cell", {"sheet": name})
            old_addresses = {}
            if pairs is not None:
                for a, b in pairs:
                    if a is None or b is None:
                        cells = rows_old[a] if a is not None else rows_new[b]
                        yield {"type": "row_removed" if b is None else "row_added", "sheet": name,
                               "row": a if b is None else b,
                               "old" if b is None else "new": {col + str(a if b is None else b): value for col, value in cells.items()}}
                        target = before if b is None else after
                        for col in cells:
                            target.pop(col + str(a if b is None else b), None)
                mapped = {}
                for address, value in before.items():
                    col, row = re.fullmatch(r"([A-Z]+)([0-9]+)", address).groups()
                    target = col + str(row_map.get(int(row), int(row)))
                    old_addresses[target] = address
                    mapped[target] = value
                before = mapped
            del old_sheet, new_sheet, old_masters, new_masters, rows_old, rows_new
            for address in [*before, *(a for a in after if a not in before)]:
                a, b = before.get(address), after.get(address)
                args = (a, b, address, name, old_addresses.get(address))
                if any(c and ("formula" in c or "shared_formula_from" in c) for c in (a, b)):
                    # Đợi ánh xạ sheet khác để nhận ra tham chiếu liên sheet chỉ dịch hàng.
                    if any("!" in str(c.get(field, "")) for c in (a, b) if c
                           for field in ("formula", "shared_formula")):
                        formulas.append(args)
                    else:
                        item = _cell_difference(*args, {name.casefold(): operations} if operations else {})
                        if item:
                            yield item
                else:
                    item = _cell_difference(*args, {})
                    if item:
                        yield item
            del before, after
        for args in formulas:
            item = _cell_difference(*args, all_operations)
            if item:
                yield item
    finally:
        old_reader.z.close()
        new_reader.z.close()


def compare(old, new, options=None):
    options = options or {}
    limit = options.get("limit", 500)
    if type(limit) is not int or limit < 1:
        raise ValueError("limit must be a positive integer")
    suffix = Path(new).suffix.lower()
    if options.get("styles") and suffix != ".xlsx":
        raise ValueError("compare --styles supports XLSX only")
    flags = {"truncated": False}
    found = (_cells(old, new, bool(options.get("styles")), flags, bool(options.get("by_position"))) if suffix == ".xlsx"
             else _docx_diff(old, new) if suffix == ".docx" else _pptx_diff(old, new))
    counts, kept = {}, []
    for item in found:
        counts[item["type"]] = counts.get(item["type"], 0) + 1
        if len(kept) < limit:
            kept.append(item)
    total = sum(counts.values())
    return {"format": suffix[1:], "identical_content": (None if flags["truncated"] and total == 0 else total == 0), "counts": counts,
            "differences": kept, "truncated": total > len(kept) or flags["truncated"],
            **({"alignment_fallbacks": flags["alignment_fallbacks"]} if flags.get("alignment_fallbacks") else {})}


def _report_value(value):
    """Bỏ vỏ JSON nhưng giữ tên thuộc tính khi có nhiều loại dữ liệu."""
    if isinstance(value, dict):
        if len(value) == 1 and next(iter(value)) in {"value", "text", "formula"}:
            return _report_value(next(iter(value.values())))
        if len(value) == 1 and next(iter(value)) in {"bookmark", "field"}:
            kind, marker = next(iter(value.items()))
            keys = ("name", "type") if kind == "bookmark" else ("instruction", "result")
            return kind + ": " + "; ".join(str(marker[k]).strip() for k in keys if marker.get(k))
        return "; ".join(f"{k}: {_report_value(v)}" for k, v in value.items())
    if isinstance(value, (list, tuple)):
        return "; ".join(_report_value(v) for v in value)
    return "" if value is None else str(value)


def _text_edits(a, b):
    """Myers có giới hạn bước sửa; không dựng ma trận cho văn bản dài, lặp."""
    frontier, trace = {1: 0}, []
    for depth in range(129):
        trace.append(frontier.copy())
        for diagonal in range(-depth, depth + 1, 2):
            down = diagonal == -depth or (diagonal != depth and
                    frontier[diagonal - 1] < frontier[diagonal + 1])
            x = frontier[diagonal + 1] if down else frontier[diagonal - 1] + 1
            y = x - diagonal
            while x < len(a) and y < len(b) and a[x] == b[y]:
                x += 1
                y += 1
            frontier[diagonal] = x
            if x < len(a) or y < len(b):
                continue
            edits = []
            for step in range(depth, 0, -1):
                previous = trace[step]
                diagonal = x - y
                down = diagonal == -step or (diagonal != step and
                        previous[diagonal - 1] < previous[diagonal + 1])
                prev_diagonal = diagonal + 1 if down else diagonal - 1
                px = previous[prev_diagonal]
                py = px - prev_diagonal
                while x > px and y > py:
                    x -= 1
                    y -= 1
                edits.append(("replace", px, x, py, y))
                x, y = px, py
            return list(reversed(edits))
    # Nhiều từ đổi cùng lúc: ghép theo từ, bật lọc từ lặp của thư viện.
    return difflib.SequenceMatcher(None, a, b, autojunk=True).get_opcodes()


def _report_fragments(old, new, vi):
    """Cắt phần chung trước khi so từ, giữ ngữ cảnh cho cả hai phía."""
    if max(len(old), len(new)) <= 200 or old == new:
        return old, new
    start, ae, be = 0, len(old), len(new)
    while start < min(ae, be) and old[start] == new[start]:
        start += 1
    while ae > start and be > start and old[ae - 1] == new[be - 1]:
        ae -= 1
        be -= 1
    def tokens(text, end):
        spans = list(re.finditer(r"\s+|[^\s]+", text[start:end]))
        return [m.group() for m in spans], [start + m.start() for m in spans] + [end]
    a, ai = tokens(old, ae)
    b, bi = tokens(new, be)
    if len(a) == len(b):
        # So trực tiếp khi số từ bằng nhau, tránh đoạn lặp làm mất các mảnh sửa.
        changes, first = [], None
        for index in range(len(a) + 1):
            different = index < len(a) and a[index] != b[index]
            if different and first is None:
                first = index
            elif not different and first is not None:
                changes.append(("replace", first, index, first, index))
                first = None
    else:
        changes = _text_edits(a, b)
    windows = []
    for kind, i, j, k, l in changes:
        if kind == "equal":
            continue
        window = (max(0, ai[i] - 40), min(len(old), ai[j] + 40),
                  max(0, bi[k] - 40), min(len(new), bi[l] + 40))
        if windows and (window[0] <= windows[-1][1] or window[2] <= windows[-1][3]):
            prev = windows[-1]
            windows[-1] = (prev[0], window[1], prev[2], window[3])
        else:
            windows.append(window)
    def excerpt(text, side):
        shown = [text[w[side]:w[side+1]] for w in windows[:6]]
        result = " … ".join(shown)
        omitted = windows[0][side] > 0 or windows[min(5, len(windows)-1)][side+1] < len(text)
        if windows[0][side] > 0:
            result = "… " + result
        if windows[min(5, len(windows)-1)][side+1] < len(text):
            result += " …"
        if len(windows) > 6:
            result += (f" [còn {len(windows)-6} đoạn khác biệt]" if vi else
                       f" [{len(windows)-6} more differing fragments]")
        if omitted:
            result += " [đã rút gọn]" if vi else " [shortened]"
        return result
    return excerpt(old, 0), excerpt(new, 2)


def _report_place(at, vi):
    labels = {"slide": ("Trang chiếu", "Slide"), "shape": ("Đối tượng", "Shape"),
              "table": ("Bảng", "Table"), "row": ("hàng", "row"),
              "paragraph": ("Đoạn", "Paragraph"), "comment": ("Bình luận", "Comment"),
              "footnote": ("Chú thích chân trang", "Footnote"), "endnote": ("Chú thích cuối", "Endnote")}
    parts = [f"{labels[k][0 if vi else 1]} {at[k]}" for k in labels if k in at]
    if not parts and "block" in at:
        parts.append(("Đoạn " if vi else "Paragraph ") + str(at["block"]))
    if at.get("content_control") and not parts:
        parts.append(("Nội dung sau khối " if vi else "Content after block ") + str(at.get("after_block", 0)))
    if at.get("notes"):
        parts.append("Ghi chú" if vi else "Notes")
    part = at.get("part", "")
    if part and part != "word/document.xml":
        parts.insert(0, part)
    return ", ".join(parts)


def _report_kind(kind, vi):
    if not vi:
        return kind.replace("_", " ")
    direct = {"added": "thêm", "removed": "xóa", "changed": "sửa", "recalculated": "tính lại",
              "hidden_changed": "đổi trạng thái ẩn", "state_changed": "đổi trạng thái sheet",
              "merged_changed": "sửa vùng gộp"}
    if kind in direct:
        return direct[kind]
    noun, _, action = kind.rpartition("_")
    nouns = {"row": "hàng", "sheet": "sheet", "slide": "trang chiếu", "comment": "bình luận",
             "hyperlink": "liên kết", "defined_name": "tên đã đặt"}
    return direct.get(action, "đổi") + " " + nouns.get(noun, noun.replace("_", " "))


def markdown_report(receipt, lang="en"):
    """Bảng dành cho người đọc; receipt vẫn giữ nguyên dữ liệu đầy đủ."""
    if lang not in {"vi", "en"}:
        raise ValueError("lang must be vi or en")
    vi = lang == "vi"
    def text(value):
        value = str(value)
        value = (value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                 .replace("\\", "&#92;").replace("|", "&#124;").replace("\r\n", "\n")
                 .replace("\r", "\n").replace("\n", "<br>"))
        for char in "`*_~":
            value = value.replace(char, f"&#{ord(char)};")
        return value
    def shortened(value):
        if len(value) > 360:
            return value[:360] + ("… [đã rút gọn]" if vi else "… [shortened]")
        return value
    lines = ["# " + ("Báo cáo so sánh" if vi else "Comparison report"), "",
             ("Tổng số khác biệt: " if vi else "Total differences: ") + str(sum(receipt["counts"].values())), ""]
    lines.extend(f"- {_report_kind(kind, vi)}: {count}" for kind, count in receipt["counts"].items())
    if receipt["truncated"]:
        lines += ["", "Danh sách đã bị cắt bởi --limit hoặc giới hạn đọc; tổng số có thể chưa đầy đủ."
                  if vi else "List cut by --limit or a reader cap; totals may be incomplete."]
    for fallback in receipt.get("alignment_fallbacks", ()):
        lines += ["", ("So theo vị trí do không đủ tin cậy để căn hàng: " if vi else
                        "Compared by position because row alignment was not trustworthy: ") + text(fallback["sheet"])]
    groups = {}
    toc_pages = 0
    for item in receipt["differences"]:
        before, after = item.get("old"), item.get("new")
        if ("new_at" in item and isinstance(before, str) and isinstance(after, str) and before != after
                and _TOC_PAGE.search(before) and _TOC_PAGE.sub("", before) == _TOC_PAGE.sub("", after)):
            toc_pages += 1
            continue
        old, new = item.get("old_at", {}), item.get("new_at", {})
        group = item.get("sheet") or new.get("section") or old.get("section") or ("Ngoài đề mục" if vi else "Outside sections")
        groups.setdefault(group, []).append(item)
    if toc_pages:
        lines += ["", f"Mục lục: {toc_pages} dòng chỉ đổi số trang, không liệt kê bên dưới." if vi else
                  f"Table of contents: {toc_pages} lines changed only their page number and are not listed below."]
    for group, items in groups.items():
        lines += ["", "## " + text(group), "", "| " + ("Vị trí | Trước | Sau" if vi else "Place | Before | After") + " |",
                  "| --- | --- | --- |"]
        for item in items:
            if "cell" in item:
                place = item["cell"]
                if item.get("old_cell") and item["old_cell"] != place and "old" in item and "new" in item:
                    place = item["old_cell"] + " → " + place
                elif "new" not in item:
                    place = item.get("old_cell", place)
            elif "row" in item:
                place = ("Hàng " if vi else "Row ") + str(item["row"])
            else:
                before, after = (_report_place(item.get(side, {}), vi) for side in ("old_at", "new_at"))
                place = before + " → " + after if before and after and before != after else before or after
                place = place or item.get("name") or item.get("sheet", "")
            place += " (" + _report_kind(item["type"], vi) + ")"
            before, after = (_report_value(item.get(side, "")) for side in ("old", "new"))
            if "old" in item and "new" in item:
                before, after = _report_fragments(before, after, vi)
            else:
                before, after = shortened(before), shortened(after)
            lines.append("| " + text(place) + " | " + text(before) + " | " + text(after) + " |")
    return "\n".join(lines) + "\n"
