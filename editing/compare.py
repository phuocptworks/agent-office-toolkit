"""So hai file Office cùng định dạng, trả danh sách khác biệt về nội dung."""

import difflib
import json
from pathlib import Path

from .doc_read import read_docx, read_pptx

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


def _docx_channels(path):
    data = read_docx(path, {"limit": EVERYTHING, "styles": True})
    body = []
    for entry in data["blocks"]:
        place = {k: entry[k] for k in ("block", "table", "content_control", "after_block") if k in entry}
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
    for kind in ("bookmarks", "fields"):
        channels[kind] = []
        for entry in data[kind]:
            # ID bookmark chỉ nối hai marker; đổi ID không đổi nội dung.
            semantic = {k: v for k, v in entry.items() if k != "id"}
            channels[kind].append((json.dumps(semantic, sort_keys=True), {kind[:-1]: entry},
                                   {k: entry[k] for k in ("part", "paragraph", "offset")}))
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


def _cells(old, new, styles, flags=None):
    from .excel_read import Reader, _names, _read_sheet, _strings, _styles

    def content(cell, masters):
        kept = {k: v for k, v in cell.items() if k != "cell"}
        if "shared_formula_from" in kept:
            kept["shared_formula"] = masters.get(kept["shared_formula_from"])
        return kept

    old_reader, new_reader = Reader(old), Reader(new)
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
            for key in ("state", "merged"):
                if old_sheet[key] != new_sheet[key]:
                    yield {"type": key + "_changed", "sheet": name, "old": old_sheet[key], "new": new_sheet[key]}
            yield from _diff_mapping(old_names.get(oi, {}), new_names.get(ni, {}), "defined_name", "name", {"sheet": name})
            old_comments = {c["cell"]: {"author": c.get("author"), "text": c.get("text")} for c in old_sheet.get("comments", ())}
            new_comments = {c["cell"]: {"author": c.get("author"), "text": c.get("text")} for c in new_sheet.get("comments", ())}
            yield from _diff_mapping(old_comments, new_comments, "comment", "cell", {"sheet": name})
            old_links = {h["cell"]: h.get("target") for h in old_sheet.get("hyperlinks", ())}
            new_links = {h["cell"]: h.get("target") for h in new_sheet.get("hyperlinks", ())}
            yield from _diff_mapping(old_links, new_links, "hyperlink", "cell", {"sheet": name})
            old_masters = {c["cell"]: c["formula"] for c in old_sheet["cells"] if "formula" in c}
            new_masters = {c["cell"]: c["formula"] for c in new_sheet["cells"] if "formula" in c}
            before = {c["cell"]: content(c, old_masters) for c in old_sheet["cells"]}
            after = {c["cell"]: content(c, new_masters) for c in new_sheet["cells"]}
            del old_sheet, new_sheet, old_masters, new_masters
            for address in [*before, *(a for a in after if a not in before)]:
                a, b = before.get(address), after.get(address)
                if a == b:
                    continue
                keys = [k for k in {**(a or {}), **(b or {})}
                        if (a or {}).get(k, _MISSING) != (b or {}).get(k, _MISSING)]
                kind = "added" if a is None else "removed" if b is None else "changed"
                if kind == "changed" and keys == ["value"] and ("formula" in a or "shared_formula_from" in a):
                    kind = "recalculated"
                yield {"type": kind, "sheet": name, "cell": address,
                       **({"old": {k: a.get(k) for k in keys}} if a else {}),
                       **({"new": {k: b.get(k) for k in keys}} if b else {})}
            del before, after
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
    found = (_cells(old, new, bool(options.get("styles")), flags) if suffix == ".xlsx"
             else _docx_diff(old, new) if suffix == ".docx" else _pptx_diff(old, new))
    counts, kept = {}, []
    for item in found:
        counts[item["type"]] = counts.get(item["type"], 0) + 1
        if len(kept) < limit:
            kept.append(item)
    total = sum(counts.values())
    return {"format": suffix[1:], "identical_content": (None if flags["truncated"] and total == 0 else total == 0), "counts": counts,
            "differences": kept, "truncated": total > len(kept) or flags["truncated"]}
