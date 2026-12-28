"""Chỉnh XLSX bằng OOXML cục bộ, tính lại qua LibreOffice độc lập."""

from __future__ import annotations
import copy
import datetime as dt
import io
import json
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from xml.parsers import expat
from lxml import etree as E

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
Q = "{" + NS + "}"
PARSER = E.XMLParser(resolve_entities=False, no_network=True, remove_blank_text=False)
CELL = re.compile(r"^([A-Z]{1,3})([1-9][0-9]*)$")
ROW = re.compile(rb'<row\b[^>]*?\br="([0-9]+)"[^>]*?(?:/>|>.*?</row>)', re.S)
STRUCTURAL = {
    "insert_rows",
    "delete_rows",
    "move_rows",
    "insert_columns",
    "delete_columns",
    "move_columns",
    "add_sheet",
    "copy_sheet",
    "rename_sheet",
    "reorder_sheet",
    "delete_sheet",
}


def node(tag, attrs=None, text=None):
    x = E.Element(Q + tag, attrs or {}, nsmap={None: NS})
    if text is not None:
        x.text = str(text)
    return x


def xml(data):
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise ValueError("DTD và entity không được hỗ trợ")
    return E.fromstring(data, PARSER)


def dump(x):
    return E.tostring(x, encoding="UTF-8", xml_declaration=True, standalone=True)


def iter_elements(raw):
    """Quét thuộc tính/text từng phần tử mà không giữ DOM toàn worksheet."""
    if b"<!DOCTYPE" in raw or b"<!ENTITY" in raw:
        raise ValueError("DTD và entity không được hỗ trợ")
    for _, el in E.iterparse(io.BytesIO(raw), events=("end",),
                             resolve_entities=False, no_network=True):
        yield el
        el.clear()
        while el.getprevious() is not None:
            del el.getparent()[0]


def normalize_worksheet(raw):
    """Đổi prefix namespace chính trên bản làm việc; giữ QName và namespace mở rộng."""
    if not re.search(rb"<[A-Za-z_][\w.-]*:", raw):
        return raw
    if not any(isinstance(el.tag, str) and el.tag.startswith(Q) and el.prefix
               for el in iter_elements(raw)):
        return raw
    declared = re.match(rb"(?:\xef\xbb\xbf)?<\?xml[^>]*?\bencoding\s*=\s*[\"']([^\"']+)", raw)
    if declared and declared[1].lower() != b"utf-8":
        # expat không đọc được mọi bảng mã; lxml đổi sang UTF-8 và giữ nguyên prefix.
        raw = dump(xml(raw))
    try:
        return _unprefix_main(raw)
    except expat.ExpatError as error:
        xml(raw)
        raise ValueError("Worksheet XML không đọc được: " + str(error)) from error


def _xml_text(value):
    if "&" in value or "<" in value or ">" in value or "\r" in value:
        value = (value.replace("&", "&amp;").replace("<", "&lt;")
                 .replace(">", "&gt;").replace("\r", "&#13;"))
    return value


def _xml_attr(value):
    return _xml_text(value).replace('"', "&quot;").replace("\t", "&#9;").replace("\n", "&#10;")


def _unprefix_main(raw):
    """Ghi lại XML theo luồng sự kiện, không dựng DOM và không chuyển cây sang root khác.

    Chuyển cây bằng lxml tốn thời gian bình phương theo số phần tử khi namespace
    được khai báo ở tổ tiên nằm ngoài cây con.
    """
    out = io.BytesIO()
    parts = ["<?xml version='1.0' encoding='UTF-8' standalone='yes'?>\n"]
    write = parts.append
    declarations = []  # khai báo namespace của phần tử sắp mở
    defaults = []  # namespace mặc định ở đầu ra, theo từng phần tử đang mở
    names = []
    is_open = False  # start tag cuối chưa đóng, để ghi được dạng <a/>
    known = {}

    def split(name):
        fields = name.split("\x01")
        if len(fields) == 1:
            result = "", name, name
        elif len(fields) == 2:
            result = fields[0], fields[1], fields[1]
        else:
            result = fields[0], fields[2] + ":" + fields[1], fields[1]
        known[name] = result
        return result

    def close_start():
        nonlocal is_open
        if is_open:
            write(">")
            is_open = False

    def start(name, attributes):
        nonlocal is_open
        close_start()
        uri, qname, local = known.get(name) or split(name)
        if uri == NS:
            qname = local
        inherited = defaults[-1] if defaults else ""
        own = dict(declarations)
        declarations.clear()
        if not defaults:
            own[""] = NS
        if ":" not in qname and own.get("", inherited) != uri:
            own[""] = uri
        defaults.append(own.get("", inherited))
        names.append(qname)
        write("<" + qname)
        if "" in own:
            write(' xmlns="' + _xml_attr(own.pop("")) + '"')
        for prefix, value in own.items():
            write(" xmlns:" + prefix + '="' + _xml_attr(value) + '"')
        for index in range(0, len(attributes), 2):
            key = attributes[index]
            write(" " + (known.get(key) or split(key))[1]
                  + '="' + _xml_attr(attributes[index + 1]) + '"')
        is_open = True

    def end(name):
        nonlocal is_open
        qname = names.pop()
        defaults.pop()
        if is_open:
            write("/>")
            is_open = False
        else:
            write("</" + qname + ">")
        if len(parts) > 8192:
            out.write("".join(parts).encode())
            parts.clear()

    def text(value):
        close_start()
        write(_xml_text(value))

    def comment(value):
        # Như trước đây, nội dung ngoài phần tử gốc không được giữ.
        if names:
            close_start()
            write("<!--" + value + "-->")

    def instruction(target, value):
        if names:
            close_start()
            write("<?" + target + (" " + value if value else "") + "?>")

    parser = expat.ParserCreate(namespace_separator="\x01")
    parser.namespace_prefixes = True
    parser.ordered_attributes = True
    parser.buffer_text = True
    parser.StartNamespaceDeclHandler = lambda prefix, uri: declarations.append((prefix or "", uri or ""))
    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = text
    parser.CommentHandler = comment
    parser.ProcessingInstructionHandler = instruction
    parser.Parse(raw, True)
    out.write("".join(parts).encode())
    return out.getvalue()


def normalize_worksheets(p, structural=False):
    changed = False
    for part in p.sheets().values():
        raw = p.read(part)
        normalized = normalize_worksheet(raw)
        if normalized != raw:
            p.put(part, normalized)
            changed = True
    return changed


def col_num(s):
    if not isinstance(s, str) or not re.fullmatch("[A-Z]{1,3}", s):
        raise ValueError("Cột phải dùng A..XFD")
    n = 0
    for c in s:
        n = n * 26 + ord(c) - 64
    if n > 16384:
        raise ValueError("Cột vượt XFD")
    return n


def col_name(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def coord(s):
    m = CELL.fullmatch(s) if isinstance(s, str) else None
    if not m or int(m[2]) > 1048576:
        raise ValueError("Tọa độ ô không hợp lệ: " + str(s))
    return col_num(m[1]), int(m[2])


def bounds(s):
    p = s.split(":") if isinstance(s, str) else []
    if len(p) not in (1, 2):
        raise ValueError("Vùng không hợp lệ")
    a = coord(p[0])
    b = coord(p[-1])
    if a[0] > b[0] or a[1] > b[1]:
        raise ValueError("Vùng đảo chiều")
    return a[0], a[1], b[0], b[1]


def allowed(op, keys, required=()):
    if not isinstance(op, dict):
        raise ValueError("Operation phải là object")
    extra = set(op) - set(keys) - {"op"}
    if extra:
        raise ValueError("Khóa operation không hỗ trợ: " + ",".join(sorted(extra)))
    missing = set(required) - set(op)
    if missing:
        raise ValueError("Thiếu khóa: " + ",".join(sorted(missing)))


class Package:
    def __init__(self, path):
        self.path = Path(path)
        self.z = zipfile.ZipFile(path)
        self.changed = {}
        self.removed = set()
        names = self.z.namelist()
        if len(set(names)) != len(names):
            raise ValueError("ZIP chứa tên trùng")
        if any(
            "vbaProject" in n
            or n.startswith(
                ("xl/externalLinks/", "xl/macrosheets/", "_xmlsignatures/", "xl/activeX/", "xl/embeddings/")
            )
            or n == "xl/connections.xml"
            for n in names
        ):
            self.z.close()
            raise ValueError(
                "Không chỉnh workbook có macro, chữ ký, external workbook link, connection, ActiveX hoặc embedding"
            )

    def read(self, name):
        return self.changed[name] if name in self.changed else self.z.read(name)

    def has(self, name):
        return name not in self.removed and (name in self.changed or name in self.z.namelist())

    def put(self, name, data):
        self.changed[name] = data
        self.removed.discard(name)

    def save(self, path):
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as out:
            for info in self.z.infolist():
                if info.filename in self.removed:
                    continue
                if info.filename in self.changed:
                    out.writestr(info, self.changed[info.filename])
                else:
                    with self.z.open(info) as src, out.open(info, "w") as dst:
                        shutil.copyfileobj(src, dst, 1024 * 256)
            existing = set(self.z.namelist())
            for name, data in self.changed.items():
                if name not in existing:
                    out.writestr(name, data)

    def sheets(self):
        rels = {
            x.get("Id"): posixpath.normpath("xl/" + x.get("Target").lstrip("/"))
            if not x.get("Target").startswith("/")
            else x.get("Target").lstrip("/")
            for x in xml(self.read("xl/_rels/workbook.xml.rels"))
        }
        root = xml(self.read("xl/workbook.xml"))
        return {x.get("name"): rels[x.get("{" + REL + "}id")] for x in root.find(Q + "sheets")}

    def sheet(self, name):
        sheets = self.sheets()
        if name not in sheets:
            raise ValueError("Không có sheet: " + str(name))
        return sheets[name]

    def close(self):
        self.z.close()


def fragment(raw, namespaces=None):
    declarations = (
        b' xmlns:r="'
        + REL.encode()
        + b'" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"'
    )
    if namespaces:
        wrapper = E.Element(Q + "root", nsmap={None: NS, "r": REL, **namespaces})
        declarations = E.tostring(wrapper)[:-2] + b">"
    else:
        declarations = b'<root xmlns="' + NS.encode() + b'"' + declarations + b">"
    try:
        return xml(declarations + raw + b"</root>")[0]
    except E.XMLSyntaxError as e:
        raise ValueError("Worksheet dùng namespace fragment không hỗ trợ: " + str(e)) from e


def worksheet_namespaces(raw):
    return next(E.iterparse(io.BytesIO(raw), events=("start",),
                            resolve_entities=False, no_network=True))[1].nsmap


def frag_dump(x):
    # Bỏ namespace thừa do wrapper; giữ declaration thực sự dùng ở thuộc tính.
    E.cleanup_namespaces(x)
    result = E.tostring(x, encoding="UTF-8")
    return result.replace(b' xmlns="' + NS.encode() + b'"', b"", 1)


def cell_value(cell, strings=None):
    if cell is None:
        return None
    return _value(cell, cell.get("t"), cell.find(Q + "v"), strings)


def _value(cell, t, v, strings):
    if t == "inlineStr":
        return "".join(cell.find(Q + "is").itertext()) if cell.find(Q + "is") is not None else ""
    if v is None:
        return None
    if t == "s":
        return strings[int(v.text)] if strings is not None else v.text
    if t in ("str", "e"):
        return v.text or ""
    if t == "b":
        return v.text == "1"
    try:
        n = float(v.text)
        return int(n) if n.is_integer() else n
    except (ValueError, TypeError):
        return v.text


def shared_strings(p):
    if not p.has("xl/sharedStrings.xml"):
        return []
    return ["".join(si.itertext()) for si in xml(p.read("xl/sharedStrings.xml"))]


def set_value(c, value, formula=False):
    for ch in list(c):
        if ch.tag in (Q + "v", Q + "f", Q + "is"):
            c.remove(ch)
    c.attrib.pop("t", None)
    if value is None:
        return
    if isinstance(value, dict):
        if not value or not ({"value", "formula"} & set(value)):
            raise ValueError("Object set_cells cần value hoặc formula; dùng style op để sửa định dạng")
        extra = set(value) - {"value", "formula", "style"}
        if extra:
            raise ValueError("Thuộc tính ô không hỗ trợ: " + ",".join(extra))
        if "formula" in value:
            if "value" in value:
                raise ValueError("Ô không nhận cả value và formula")
            set_value(c, value["formula"], True)
        elif "value" in value:
            set_value(c, value["value"])
        if "style" in value:
            if type(value["style"]) is not int or value["style"] < 0:
                raise ValueError("style phải là chỉ số không âm")
            c.set("s", str(value["style"]))
        return
    if formula:
        if not isinstance(value, str) or not value.lstrip("=") or len(value) > 8192:
            raise ValueError("Formula phải là chuỗi không rỗng")
        f = node("f", text=value[1:] if value.startswith("=") else value)
        c.append(f)
    elif isinstance(value, bool):
        c.set("t", "b")
        c.append(node("v", text=int(value)))
    elif type(value) in (int, float):
        if not math.isfinite(value):
            raise ValueError("Giá trị số không hữu hạn")
        c.append(node("v", text=value))
    elif isinstance(value, str):
        if len(value) > 32767 or re.search("[\x00-\x08\x0b\x0c\x0e-\x1f]", value):
            raise ValueError("Chuỗi ô không hợp lệ")
        c.set("t", "inlineStr")
        i = node("is")
        t = node("t", text=value)
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        i.append(t)
        c.append(i)
    else:
        raise ValueError("Giá trị ô chỉ nhận null, boolean, số, chuỗi hoặc object")


def patch_cells(raw, changes=None, transform=None, region=None):
    """Chuẩn hóa prefix chính nếu có, sau đó chỉ sửa từng hàng bị chạm."""
    raw = normalize_worksheet(raw)
    namespaces = worksheet_namespaces(raw)
    if len(ROW.findall(raw)) != len(re.findall(rb"<row\b", raw)):
        raise ValueError("Worksheet có row thiếu r hoặc cấu trúc không hỗ trợ")
    changes = changes or {}
    byrow = {}
    for address, value in changes.items():
        c, r = coord(address)
        byrow.setdefault(r, {})[address] = value
    seen = set()

    def update(m):
        r = int(m[1])
        wanted = byrow.get(r)
        if wanted is None and (transform is None or region and not region[1] <= r <= region[3]):
            return m[0]
        row = fragment(m[0], namespaces)
        seen.add(r)
        cells = {c.get("r"): c for c in row if c.tag == Q + "c"}
        if wanted:
            for address, value in wanted.items():
                c = cells.get(address)
                if c is None:
                    c = node("c", {"r": address})
                    row.append(c)
                set_value(c, value)
        if transform:
            for c in row:
                if c.tag != Q + "c":
                    continue
                cn, rn = coord(c.get("r"))
                if region is None or region[0] <= cn <= region[2] and region[1] <= rn <= region[3]:
                    transform(c)
        row[:] = sorted(row, key=lambda c: coord(c.get("r"))[0] if c.tag == Q + "c" else 99999)
        return frag_dump(row)

    result = ROW.sub(update, raw)
    missing = sorted(set(byrow) - seen)
    if missing:
        # Hàng mới được chèn đúng thứ tự trong sheetData.
        allrows = {int(m[1]): m[0] for m in ROW.finditer(result)}
        for r in missing:
            row = node("row", {"r": str(r)})
            for address, value in sorted(byrow[r].items(), key=lambda x: coord(x[0])[0]):
                c = node("c", {"r": address})
                set_value(c, value)
                row.append(c)
            allrows[r] = frag_dump(row)
        data = b"".join(allrows[r] for r in sorted(allrows))
        result = re.sub(
            rb"<sheetData\b[^>]*(?:/>|>.*?</sheetData>)",
            lambda m: b"<sheetData>" + data + b"</sheetData>",
            result,
            count=1,
            flags=re.S,
        )
    # Excel tự suy ra used range; dimension cũ có thể bỏ sót ô mới.
    result = re.sub(rb"<dimension\b[^>]*/>", b"", result, count=1)
    return result


ORDER = [
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetCalcPr",
    "sheetProtection",
    "protectedRanges",
    "scenarios",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews",
    "mergeCells",
    "phoneticPr",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "smartTags",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
]


def set_element(raw, tag, element, append=False):
    data = frag_dump(element) if element is not None else b""
    pat = rb"<" + tag.encode() + rb"\b[^>]*(?:/>|>.*?</" + tag.encode() + rb">)"
    if not append and re.search(pat, raw, re.S):
        return re.sub(pat, lambda m: data, raw, count=1, flags=re.S)
    if not data:
        return raw
    later = ORDER[ORDER.index(tag) + 1 :]
    positions = [m.start() for t in later if (m := re.search(rb"<" + t.encode() + rb"\b", raw))]
    at = min(positions) if positions else raw.rfind(b"</worksheet>")
    if at < 0:
        raise ValueError("Worksheet namespace/prefix không hỗ trợ")
    return raw[:at] + data + raw[at:]


def get_element(raw, tag):
    m = re.search(rb"<" + tag.encode() + rb"\b[^>]*(?:/>|>.*?</" + tag.encode() + rb">)", raw, re.S)
    return fragment(m[0], worksheet_namespaces(raw)) if m else None


def add_rel(p, part, target, kind, external=False):
    path = posixpath.dirname(part) + "/_rels/" + posixpath.basename(part) + ".rels"
    root = xml(p.read(path)) if p.has(path) else E.Element("{" + PKG + "}Relationships", nsmap={None: PKG})
    ids = {x.get("Id") for x in root}
    i = 1
    while "rId" + str(i) in ids:
        i += 1
    attrs = {"Id": "rId" + str(i), "Type": REL + "/" + kind, "Target": target}
    if external:
        attrs["TargetMode"] = "External"
    E.SubElement(root, "{" + PKG + "}Relationship", attrs)
    p.put(path, dump(root))
    return attrs["Id"]


def content_type(p, name, ctype):
    root = xml(p.read("[Content_Types].xml"))
    if not any(x.get("PartName") == "/" + name for x in root):
        E.SubElement(root, "{" + CT + "}Override", {"PartName": "/" + name, "ContentType": ctype})
    p.put("[Content_Types].xml", dump(root))


def style_index(p, spec):
    if type(spec) is int:
        root = xml(p.read("xl/styles.xml"))
        n = len(root.find(Q + "cellXfs"))
        if not 0 <= spec < n:
            raise ValueError("Style index không tồn tại")
        return spec
    if not isinstance(spec, dict):
        raise ValueError("Style phải là index hoặc object")
    allowed(spec, {"font", "fill", "number_format", "alignment", "border", "base"})
    root = xml(p.read("xl/styles.xml"))
    xfs = root.find(Q + "cellXfs")
    base = spec.get("base", 0)
    if type(base) is not int or not 0 <= base < len(xfs):
        raise ValueError("Style base không tồn tại")
    xf = copy.deepcopy(xfs[base])

    def add_component(tag, child, attr):
        parent = root.find(Q + tag)
        parent.append(child)
        parent.set("count", str(len(parent)))
        xf.set(attr, str(len(parent) - 1))

    if "font" in spec:
        f = spec["font"]
        allowed(f, {"name", "size", "bold", "italic", "underline", "color"})
        if "size" in f and (type(f["size"]) not in (int, float) or not 1 <= f["size"] <= 409):
            raise ValueError("Font size cần 1..409")
        for key in ("bold", "italic", "underline"):
            if key in f and type(f[key]) is not bool:
                raise ValueError("Font flag cần boolean")
        font = copy.deepcopy(root.find(Q + "fonts")[int(xf.get("fontId", "0"))])
        for key, tag in [("name", "name"), ("size", "sz")]:
            if key in f:
                old = font.find(Q + tag)
                if old is not None:
                    font.remove(old)
                font.append(node(tag, {"val": str(f[key])}))
        for key, tag in [("bold", "b"), ("italic", "i"), ("underline", "u")]:
            if key in f:
                old = font.find(Q + tag)
                if old is not None:
                    font.remove(old)
                if f[key]:
                    font.append(node(tag))
        if "color" in f:
            old = font.find(Q + "color")
            if old is not None:
                font.remove(old)
            font.append(node("color", {"rgb": color(f["color"])}))
        add_component("fonts", font, "fontId")
        xf.set("applyFont", "1")
    if "fill" in spec:
        fill = node("fill")
        pat = node("patternFill", {"patternType": "solid"})
        pat.append(node("fgColor", {"rgb": color(spec["fill"])}))
        pat.append(node("bgColor", {"indexed": "64"}))
        fill.append(pat)
        add_component("fills", fill, "fillId")
        xf.set("applyFill", "1")
    if "number_format" in spec:
        fmts = root.find(Q + "numFmts")
        if fmts is None:
            fmts = node("numFmts", {"count": "0"})
            root.insert(0, fmts)
        index = max([163] + [int(x.get("numFmtId")) for x in fmts]) + 1
        fmts.append(node("numFmt", {"numFmtId": str(index), "formatCode": str(spec["number_format"])}))
        fmts.set("count", str(len(fmts)))
        xf.set("numFmtId", str(index))
        xf.set("applyNumberFormat", "1")
    if "alignment" in spec:
        a = spec["alignment"]
        allowed(a, {"horizontal", "vertical", "wrapText", "textRotation", "indent", "shrinkToFit"})
        if "horizontal" in a and a["horizontal"] not in {
            "general",
            "left",
            "center",
            "right",
            "fill",
            "justify",
            "centerContinuous",
            "distributed",
        }:
            raise ValueError("Horizontal alignment không hợp lệ")
        if "vertical" in a and a["vertical"] not in {"top", "center", "bottom", "justify", "distributed"}:
            raise ValueError("Vertical alignment không hợp lệ")
        old = xf.find(Q + "alignment")
        attrs = dict(old.attrib) if old is not None else {}
        if old is not None:
            xf.remove(old)
        attrs.update({k: str(int(v)) if isinstance(v, bool) else str(v) for k, v in a.items()})
        at = next((i for i, child in enumerate(xf)
                   if child.tag in {Q + "protection", Q + "extLst"}), len(xf))
        xf.insert(at, node("alignment", attrs))
        xf.set("applyAlignment", "1")
    if "border" in spec:
        b = spec["border"]
        allowed(b, {"left", "right", "top", "bottom"})
        border = copy.deepcopy(root.find(Q + "borders")[int(xf.get("borderId", "0"))])
        for side in ["left", "right", "top", "bottom", "diagonal"]:
            if side not in b:
                continue
            v = b.get(side)
            el = node(side)
            old = border.find(Q + side)
            if old is not None:
                border.remove(old)
            if v:
                if isinstance(v, str):
                    el.set("style", v)
                else:
                    allowed(v, {"style", "color"})
                    el.set("style", v.get("style", "thin"))
                    if "color" in v:
                        el.append(node("color", {"rgb": color(v["color"])}))
            border.append(el)
        border[:] = sorted(
            border,
            key=lambda x: [
                "start",
                "end",
                "left",
                "right",
                "top",
                "bottom",
                "diagonal",
                "vertical",
                "horizontal",
            ].index(E.QName(x).localname),
        )
        add_component("borders", border, "borderId")
        xf.set("applyBorder", "1")
    existing = [E.tostring(x) for x in xfs]
    value = E.tostring(xf)
    if value in existing:
        return existing.index(value)
    xfs.append(xf)
    xfs.set("count", str(len(xfs)))
    p.put("xl/styles.xml", dump(root))
    return len(xfs) - 1


def color(s):
    if not isinstance(s, str):
        raise ValueError("Màu phải là hex RGB/ARGB")
    s = s.lstrip("#").upper()
    if len(s) == 6:
        s = "FF" + s
    if not re.fullmatch("[A-F0-9]{8}", s):
        raise ValueError("Màu phải là hex RGB/ARGB")
    return s


def translate_formula(formula, dx, dy):
    from openpyxl.formula.tokenizer import Tokenizer, TokenizerError

    def column(value):
        fixed = value.startswith('$')
        n = col_num(value.lstrip('$').upper()) + (0 if fixed else dx)
        if not 1 <= n <= 16384:
            raise ValueError("Fill formula tạo #REF!")
        return ('$' if fixed else '') + col_name(n)

    def row(value):
        fixed = value.startswith('$')
        n = int(value.lstrip('$')) + (0 if fixed else dy)
        if not 1 <= n <= 1048576:
            raise ValueError("Fill formula tạo #REF!")
        return ('$' if fixed else '') + str(n)

    def reference(value):
        sheet, sep, ref = value.rpartition('!')
        prefix = sheet + sep
        # Tên cột bảng không phải tọa độ; giữ nguyên structured references.
        if '[' in ref or ']' in ref:
            return value
        if re.fullmatch(r'\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}', ref):
            return prefix + ':'.join(column(x) for x in ref.split(':'))
        if re.fullmatch(r'\$?[1-9][0-9]*:\$?[1-9][0-9]*', ref):
            return prefix + ':'.join(row(x) for x in ref.split(':'))
        if ':' in ref:
            return prefix + ':'.join(reference(x) for x in ref.split(':'))
        match = re.fullmatch(r'(\$?[A-Za-z]{1,3})(\$?[1-9][0-9]*)', ref)
        if match:
            try:
                coord(ref.replace('$', '').upper())
            except ValueError:
                return value  # Tên hợp lệ nằm ngoài miền địa chỉ Excel.
            return prefix + column(match[1]) + row(match[2])
        return value

    try:
        tokens = Tokenizer(formula if formula.startswith('=') else '=' + formula).items
        result = ''.join(reference(t.value) if t.type == 'OPERAND' and t.subtype == 'RANGE' else t.value
                         for t in tokens)
    except TokenizerError as exc:
        raise ValueError("Không thể dịch cú pháp công thức này an toàn") from exc
    return ('=' if formula.startswith('=') else '') + result


def normalize_value(p, value):
    if not isinstance(value, dict) or "date" not in value:
        return value
    allowed(value, {"date", "style"}, {"date"})
    try:
        date = dt.datetime.fromisoformat(value["date"])
    except (TypeError, ValueError) as e:
        raise ValueError("date cần ISO 8601 không có timezone") from e
    if date.tzinfo is not None:
        raise ValueError("Excel date không hỗ trợ timezone")
    workbook = xml(p.read("xl/workbook.xml"))
    pr = workbook.find(Q + "workbookPr")
    epoch1904 = pr is not None and pr.get("date1904") in ("1", "true")
    epoch = dt.datetime(1904, 1, 1) if epoch1904 else dt.datetime(1899, 12, 30)
    serial = (date - epoch).total_seconds() / 86400
    if not epoch1904 and date < dt.datetime(1900, 3, 1):
        serial -= 1
    result = {"value": serial}
    result["style"] = (
        value["style"] if "style" in value else style_index(p, {"number_format": "yyyy-mm-dd hh:mm:ss"})
    )
    return result


def check_shared_targets(raw, cells):
    """Chỉ cho phép sửa ô nằm ngoài các nhóm công thức có phạm vi rõ ràng."""
    targets = [coord(address) for address in cells]
    groups = {}
    members = []
    for _, cell in E.iterparse(
        io.BytesIO(raw), events=("end",), tag=Q + "c", resolve_entities=False, no_network=True
    ):
        formula = cell.find(Q + "f")
        if formula is not None and formula.get("t") in {"array", "dataTable"}:
            raise ValueError("Không sửa sheet có array/dataTable formula")
        if formula is not None and formula.get("t") == "shared":
            group = formula.get("si")
            if not group or not group.isdigit():
                raise ValueError("Thiếu shared formula index")
            if formula.get("ref"):
                if group in groups or not formula.text:
                    raise ValueError("Shared formula master không hợp lệ")
                groups[group] = bounds(formula.get("ref"))
            members.append((group, coord(cell.get("r"))))
        cell.clear()
        while cell.getprevious() is not None:
            del cell.getparent()[0]

    def inside(point, rect):
        x, y = point
        return rect[0] <= x <= rect[2] and rect[1] <= y <= rect[3]

    if any(group not in groups or not inside(point, groups[group]) for group, point in members):
        raise ValueError("Shared formula thiếu master hoặc sai phạm vi")
    if any(inside(point, rect) for rect in groups.values() for point in targets):
        raise ValueError("Không sửa ô thuộc nhóm shared formula")


def _check_merge_content(p, part, region):
    def subordinate(address):
        c, r = coord(address)
        return region[0] <= c <= region[2] and region[1] <= r <= region[3] and (c, r) != region[:2]

    for address, value, formula, *_ in scan_cells(p, part):
        if subordinate(address) and (value is not None or formula is not None):
            raise ValueError("Merge sẽ che hoặc làm mất nội dung ngoài ô đầu")
    relpath = posixpath.dirname(part) + '/_rels/' + posixpath.basename(part) + '.rels'
    if p.has(relpath):
        for rel in xml(p.read(relpath)):
            if rel.get('Type', '').rsplit('/', 1)[-1] not in {'comments', 'threadedComment', 'threadedComments'}:
                continue
            target = rel.get('Target')
            path = posixpath.normpath(posixpath.dirname(part) + '/' + target) if not target.startswith('/') else target.lstrip('/')
            if any(subordinate(x.get('ref')) for x in xml(p.read(path)).iter() if x.get('ref')):
                raise ValueError("Merge sẽ che hoặc làm mất comment ngoài ô đầu")


def local_operation(p, op):
    kind = op.get("op")
    for key in [
        "styles",
        "match_case",
        "whole_cell",
        "formulas",
        "hidden",
        "allow_blank",
        "stop_if_true",
        "delete",
        "legend",
        "gridlines",
    ]:
        if key in op and type(op[key]) is not bool:
            raise ValueError(key + " phải là boolean")
    if kind == "defined_name":
        allowed(op, {"name", "formula", "sheet", "delete"}, {"name"})
        if (
            not isinstance(op["name"], str)
            or not re.fullmatch(r"[A-Za-z_\\][A-Za-z0-9_.\\]*", op["name"])
            or CELL.fullmatch(op["name"])
        ):
            raise ValueError("Defined name không hợp lệ")
        root = xml(p.read("xl/workbook.xml"))
        names = root.find(Q + "definedNames")
        if names is None:
            names = node("definedNames")
            at = next(
                (
                    i
                    for i, x in enumerate(root)
                    if E.QName(x).localname
                    in {
                        "calcPr",
                        "oleSize",
                        "customWorkbookViews",
                        "pivotCaches",
                        "smartTagPr",
                        "smartTagTypes",
                        "webPublishing",
                        "fileRecoveryPr",
                        "webPublishObjects",
                        "extLst",
                    }
                ),
                len(root),
            )
            root.insert(at, names)
        scope = str(list(p.sheets()).index(op["sheet"])) if op.get("sheet") else None
        for x in list(names):
            if x.get("name").casefold() == op["name"].casefold() and x.get("localSheetId") == scope:
                names.remove(x)
        if not op.get("delete"):
            if not isinstance(op.get("formula"), str):
                raise ValueError("Thiếu formula cho defined_name")
            attrs = {"name": op["name"]}
            if scope is not None:
                attrs["localSheetId"] = scope
            names.append(node("definedName", attrs, op["formula"].lstrip("=")))
        p.put("xl/workbook.xml", dump(root))
        return True
    if "sheet" not in op:
        raise ValueError("Operation cần sheet")
    part = p.sheet(op["sheet"])
    raw = p.read(part)
    if kind in {"comment", "remove_comment"}:
        from .excel_threaded import refuse_comment_edit
        refuse_comment_edit(p, part, op.get("cell"))
    data = False
    if kind in {
        "set_cells",
        "set_range",
        "import_data",
        "clear_range",
        "find_replace",
        "fill_formula",
        "set_formula",
        "copy_range",
        "table",
    } and re.search(rb'<f\b[^>]*\bt="(?:shared|array|dataTable)"', raw):
        if kind != "set_cells" or not isinstance(op.get("cells"), dict):
            raise ValueError("Không sửa hàng loạt trên sheet có shared/array/dataTable formula")
        check_shared_targets(raw, op["cells"])
    if kind == "set_cells":
        allowed(op, {"sheet", "cells"}, {"cells"})
        if not isinstance(op["cells"], dict) or not op["cells"]:
            raise ValueError("cells phải là object không rỗng")
        for value in op["cells"].values():
            if isinstance(value, dict) and "style" in value:
                style_index(p, value["style"])
        raw = patch_cells(raw, {a: normalize_value(p, v) for a, v in op["cells"].items()})
        data = True
    elif kind in ("set_range", "import_data"):
        allowed(op, {"sheet", "start", "values"}, {"start", "values"})
        c, r = coord(op["start"])
        values = op["values"]
        if not isinstance(values, list) or not values or any(not isinstance(row, list) for row in values):
            raise ValueError("values phải là ma trận không rỗng")
        changes = {col_name(c + j) + str(r + i): v for i, row in enumerate(values) for j, v in enumerate(row)}
        if not changes:
            raise ValueError("Ma trận rỗng")
        for v in changes.values():
            if isinstance(v, dict) and "style" in v:
                style_index(p, v["style"])
        raw = patch_cells(raw, {a: normalize_value(p, v) for a, v in changes.items()})
        data = True
    elif kind == "clear_range":
        allowed(op, {"sheet", "range", "styles"}, {"range"})
        region = bounds(op["range"])

        def clear(c):
            set_value(c, None)
            if op.get("styles"):
                c.attrib.pop("s", None)

        raw = patch_cells(raw, transform=clear, region=region)
        data = True
    elif kind == "find_replace":
        allowed(
            op,
            {"sheet", "find", "replace", "range", "match_case", "whole_cell", "formulas"},
            {"find", "replace"},
        )
        if not isinstance(op["find"], str) or not op["find"] or not isinstance(op["replace"], str):
            raise ValueError("find/replace phải là chuỗi; find không rỗng")
        strings = shared_strings(p)
        pattern = re.compile(re.escape(op["find"]), 0 if op.get("match_case", True) else re.I)

        def replace(c):
            f = c.find(Q + "f")
            if f is not None:
                if not op.get("formulas"):
                    return
                old = f.text or ""
            else:
                old = cell_value(c, strings)
            if not isinstance(old, str):
                return
            if op.get("whole_cell") and pattern.fullmatch(old) is None:
                return
            new = pattern.sub(lambda m: op["replace"], old)
            if new != old:
                set_value(c, new, f is not None)

        raw = patch_cells(raw, transform=replace, region=bounds(op["range"]) if "range" in op else None)
        data = True
    elif kind in ("fill_formula", "set_formula"):
        allowed(op, {"sheet", "range", "formula", "origin"}, {"range", "formula"})
        c, r, c2, r2 = bounds(op["range"])
        oc, orr = coord(op.get("origin", col_name(c) + str(r)))
        if not isinstance(op["formula"], str):
            raise ValueError("formula phải là chuỗi")
        changes = {
            col_name(cc) + str(rr): {"formula": translate_formula(op["formula"], cc - oc, rr - orr)}
            for rr in range(r, r2 + 1)
            for cc in range(c, c2 + 1)
        }
        raw = patch_cells(raw, {a: normalize_value(p, v) for a, v in changes.items()})
        data = True
    elif kind == "style":
        allowed(op, {"sheet", "range", "style"}, {"range", "style"})
        region = bounds(op["range"])
        style = op["style"]
        indices = {}

        def index_for(base):
            if base not in indices:
                indices[base] = (
                    style_index(p, {**style, "base": style.get("base", base)})
                    if isinstance(style, dict)
                    else style_index(p, style)
                )
            return indices[base]

        def set_style(c):
            c.set("s", str(index_for(int(c.get("s", "0")))))

        existing = {m.group(1).decode() for m in re.finditer(rb'<c\b[^>]*\br="([A-Z]+[0-9]+)"', raw)}
        new = {
            col_name(c) + str(r): {"value": None, "style": index_for(0)}
            for r in range(region[1], region[3] + 1)
            for c in range(region[0], region[2] + 1)
            if col_name(c) + str(r) not in existing
        }
        raw = patch_cells(raw, new, transform=set_style, region=region)
    elif kind == "column_width":
        allowed(op, {"sheet", "columns", "width", "hidden"}, {"columns"})
        cols = op["columns"].split(":")
        a = col_num(cols[0])
        b = col_num(cols[-1])
        width = op.get("width")
        if (
            len(cols) > 2
            or b < a
            or width is not None
            and (not isinstance(width, (int, float)) or not 0 <= width <= 255)
        ):
            raise ValueError("Chiều rộng/cột không hợp lệ")
        old = get_element(raw, "cols")
        merged = {}
        if old is not None:
            for x in old:
                for n in range(int(x.get("min")), int(x.get("max")) + 1):
                    merged[n] = dict(x.attrib)
        for n in range(a, b + 1):
            attrs = merged.setdefault(n, {"min": str(n), "max": str(n)})
            if width is not None:
                attrs.update(width=str(width), customWidth="1")
            if "hidden" in op:
                attrs["hidden"] = str(int(bool(op["hidden"])))
        el = node("cols")
        for n, attrs in sorted(merged.items()):
            attrs.update(min=str(n), max=str(n))
            el.append(node("col", attrs))
        raw = set_element(raw, "cols", el)
    elif kind == "row_height":
        allowed(op, {"sheet", "start", "end", "height", "hidden"}, {"start", "end"})
        a, b = op["start"], op["end"]
        if type(a) is not int or type(b) is not int or not 1 <= a <= b <= 1048576:
            raise ValueError("Hàng không hợp lệ")
        height = op.get("height")
        if height is not None and (not isinstance(height, (int, float)) or not 0 <= height <= 409):
            raise ValueError("Chiều cao không hợp lệ")
        namespaces = worksheet_namespaces(raw)

        def row_change(m):
            r = int(m[1])
            if not a <= r <= b:
                return m[0]
            x = fragment(m[0], namespaces)
            if height is not None:
                x.set("ht", str(height))
                x.set("customHeight", "1")
            if "hidden" in op:
                x.set("hidden", str(int(bool(op["hidden"]))))
            return frag_dump(x)

        existing = {int(m[1]) for m in ROW.finditer(raw)}
        missing = {"A" + str(r): None for r in range(a, b + 1) if r not in existing}
        if missing:
            raw = patch_cells(raw, missing)
        raw = ROW.sub(row_change, raw)
    elif kind in ("merge", "unmerge"):
        allowed(op, {"sheet", "range"}, {"range"})
        b = bounds(op["range"])
        if kind == "merge":
            _check_merge_content(p, part, b)
        el = get_element(raw, "mergeCells")
        if el is None:
            el = node("mergeCells")
        for x in list(el):
            a = bounds(x.get("ref"))
            intersects = a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]
            if intersects:
                if kind == "merge" and a != b:
                    raise ValueError("Vùng merge chồng lấn")
                if kind == "unmerge" and not (b[0] <= a[0] <= a[2] <= b[2] and b[1] <= a[1] <= a[3] <= b[3]):
                    raise ValueError("Unmerge phải bao trọn vùng merge hiện hữu")
                el.remove(x)
        if kind == "merge":
            el.append(node("mergeCell", {"ref": op["range"]}))
        el.set("count", str(len(el)))
        raw = set_element(raw, "mergeCells", el if len(el) else None)
    elif kind == "auto_filter":
        allowed(op, {"sheet", "range"}, {"range"})
        bounds(op["range"])
        raw = set_element(raw, "autoFilter", node("autoFilter", {"ref": op["range"]}))
    elif kind == "freeze_panes":
        allowed(op, {"sheet", "cell"}, {"cell"})
        c, r = coord(op["cell"])
        views = get_element(raw, "sheetViews")
        if views is None:
            views = node("sheetViews")
            views.append(node("sheetView", {"workbookViewId": "0"}))
        view = views[0]
        for x in list(view):
            if x.tag == Q + "pane":
                view.remove(x)
        if c > 1 or r > 1:
            attrs = {
                "topLeftCell": op["cell"],
                "state": "frozen",
                "activePane": "bottomRight" if c > 1 and r > 1 else "bottomLeft" if r > 1 else "topRight",
            }
            if c > 1:
                attrs["xSplit"] = str(c - 1)
            if r > 1:
                attrs["ySplit"] = str(r - 1)
            view.insert(0, node("pane", attrs))
        raw = set_element(raw, "sheetViews", views)
    elif kind == "sheet_properties":
        allowed(op, {"sheet", "tab_color", "state", "gridlines", "zoom"})
        if not {"tab_color", "state", "gridlines", "zoom"} & set(op):
            raise ValueError("sheet_properties cần ít nhất một thuộc tính")
        if "tab_color" in op:
            pr = get_element(raw, "sheetPr")
            if pr is None:
                pr = node("sheetPr")
            for x in pr.findall(Q + "tabColor"):
                pr.remove(x)
            if op["tab_color"] is not None:
                pr.insert(0, node("tabColor", {"rgb": color(op["tab_color"])}))
            raw = set_element(raw, "sheetPr", pr)
        if "gridlines" in op or "zoom" in op:
            views = get_element(raw, "sheetViews")
            if views is None:
                views = node("sheetViews")
            view = views.find(Q + "sheetView")
            if view is None:
                view = node("sheetView", {"workbookViewId": "0"})
                views.append(view)
            if "gridlines" in op:
                view.set("showGridLines", "1" if op["gridlines"] else "0")
            if "zoom" in op:
                if type(op["zoom"]) is not int or not 10 <= op["zoom"] <= 400:
                    raise ValueError("zoom phải là số nguyên từ 10 đến 400")
                view.set("zoomScale", str(op["zoom"]))
            raw = set_element(raw, "sheetViews", views)
        if "state" in op:
            if op["state"] not in ("visible", "hidden", "veryHidden"):
                raise ValueError("state phải là visible, hidden hoặc veryHidden")
            root = xml(p.read("xl/workbook.xml"))
            sheets_el = root.find(Q + "sheets")
            sheets = list(sheets_el)
            for x in sheets:
                if x.get("name") == op["sheet"]:
                    x.set("state", op["state"])
            shown = [i for i, x in enumerate(sheets) if x.get("state", "visible") == "visible"]
            if not shown:
                raise ValueError("Workbook phải còn ít nhất một sheet hiện")
            # Tab đang mở không được là sheet ẩn, nếu không Excel báo lỗi file.
            wb_views = list(root.iter(Q + "workbookView"))
            if not wb_views and 0 not in shown:
                book_views = root.find(Q + "bookViews")
                if book_views is None:
                    book_views = node("bookViews")
                    root.insert(list(root).index(sheets_el), book_views)
                wb_views = [node("workbookView", {"activeTab": str(shown[0])})]
                book_views.append(wb_views[0])
            for view in wb_views:
                if int(view.get("activeTab", 0)) not in shown:
                    view.set("activeTab", str(shown[0]))
                if int(view.get("firstSheet", 0)) not in shown:
                    view.set("firstSheet", str(shown[0]))
            p.put("xl/workbook.xml", dump(root))
            if op["state"] != "visible":
                views = get_element(raw, "sheetViews")
                if views is not None:
                    changed = False
                    for sv in views.findall(Q + "sheetView"):
                        if "tabSelected" in sv.attrib:
                            del sv.attrib["tabSelected"]
                            changed = True
                    if changed:
                        raw = set_element(raw, "sheetViews", views)
    elif kind == "validation":
        allowed(
            op,
            {
                "sheet",
                "range",
                "type",
                "operator",
                "formula1",
                "formula2",
                "allow_blank",
                "error",
                "prompt",
                "delete",
            },
            {"range"},
        )
        bounds(op["range"])
        el = get_element(raw, "dataValidations")
        if el is None:
            el = node("dataValidations")
        for x in list(el):
            if x.get("sqref") == op["range"]:
                el.remove(x)
        if not op.get("delete"):
            typ = op.get("type", "list")
            if typ not in {"list", "whole", "decimal", "date", "time", "textLength", "custom"}:
                raise ValueError("Validation type không hỗ trợ")
            if "operator" in op and op["operator"] not in {
                "between",
                "notBetween",
                "equal",
                "notEqual",
                "lessThan",
                "lessThanOrEqual",
                "greaterThan",
                "greaterThanOrEqual",
            }:
                raise ValueError("Validation operator không hợp lệ")
            if "formula1" not in op:
                raise ValueError("Validation cần formula1")
            attrs = {
                "sqref": op["range"],
                "type": typ,
                "allowBlank": str(int(op.get("allow_blank", True))),
                "showErrorMessage": "1",
            }
            for k in ["operator", "error", "prompt"]:
                if k in op:
                    attrs[k] = str(op[k])
            val = node("dataValidation", attrs)
            for k in ["formula1", "formula2"]:
                if k in op:
                    val.append(node(k, text=op[k]))
            el.append(val)
        el.set("count", str(len(el)))
        raw = set_element(raw, "dataValidations", el if len(el) else None)
    elif kind == "conditional_format":
        allowed(
            op,
            {"sheet", "range", "formula", "style", "priority", "stop_if_true"},
            {"range", "formula", "style"},
        )
        bounds(op["range"])
        # Tái sử dụng thành phần style từ cellXf để tạo differential style.
        idx = style_index(p, op["style"])
        styles = xml(p.read("xl/styles.xml"))
        dxfs = styles.find(Q + "dxfs")
        if dxfs is None:
            dxfs = node("dxfs")
            at = next((i for i, child in enumerate(styles)
                       if child.tag in {Q + "tableStyles", Q + "colors", Q + "extLst"}), len(styles))
            styles.insert(at, dxfs)
        xf = styles.find(Q + "cellXfs")[idx]
        dxf = node("dxf")
        # Thứ tự CT_Dxf: font, numFmt, fill, alignment, border, protection.
        for tag in ("font", "numFmt", "fill", "alignment", "border", "protection"):
            if tag == "numFmt":
                number = xf.get("numFmtId", "0")
                if int(number):
                    from openpyxl.styles.numbers import BUILTIN_FORMATS

                    custom = styles.find(f'{Q}numFmts/{Q}numFmt[@numFmtId="{number}"]')
                    code = custom.get("formatCode") if custom is not None else BUILTIN_FORMATS.get(int(number))
                    if code is None:
                        raise ValueError("Conditional format có number format chưa hỗ trợ")
                    dxf.append(node("numFmt", {"numFmtId": number, "formatCode": code}))
            elif tag in ("alignment", "protection"):
                if xf.find(Q + tag) is not None:
                    dxf.append(copy.deepcopy(xf.find(Q + tag)))
            else:
                index = int(xf.get(tag + "Id", "0"))
                if index:
                    component = copy.deepcopy(styles.find(Q + tag + "s")[index])
                    if tag == "fill":
                        pattern = component.find(Q + "patternFill")
                        if pattern is not None and pattern.get("patternType") == "solid":
                            foreground = pattern.find(Q + "fgColor")
                            if foreground is not None:
                                # Differential fill dùng bgColor; cell fill vẫn dùng fgColor.
                                background = copy.deepcopy(foreground)
                                background.tag = Q + "bgColor"
                                pattern.clear()
                                pattern.append(background)
                    dxf.append(component)
        dxfs.append(dxf)
        dxfs.set("count", str(len(dxfs)))
        p.put("xl/styles.xml", dump(styles))
        cf = node("conditionalFormatting", {"sqref": op["range"]})
        rule = node(
            "cfRule",
            {
                "type": "expression",
                "dxfId": str(len(dxfs) - 1),
                "priority": str(op.get("priority", 1)),
                "stopIfTrue": str(int(op.get("stop_if_true", False))),
            },
        )
        rule.append(node("formula", text=op["formula"].lstrip("=")))
        cf.append(rule)
        raw = set_element(raw, "conditionalFormatting", cf, append=True)
    elif kind == "print_settings":
        allowed(
            op,
            {
                "sheet",
                "area",
                "orientation",
                "paper_size",
                "fit_width",
                "fit_height",
                "margins",
                "repeat_rows",
                "repeat_columns",
            },
        )
        if "orientation" in op and op["orientation"] not in ("portrait", "landscape", "default"):
            raise ValueError("Orientation không hợp lệ")
        for key in ("paper_size", "fit_width", "fit_height"):
            if key in op and (type(op[key]) is not int or op[key] < 0):
                raise ValueError(key + " phải là số nguyên không âm")
        if "area" in op:
            bounds(op["area"])
            local_operation(
                p,
                {
                    "op": "defined_name",
                    "name": "_xlnm.Print_Area",
                    "sheet": op["sheet"],
                    "formula": absolute_print_formula("'" + op["sheet"].replace("'", "''") + "'!" + op["area"]),
                },
            )
        if "repeat_rows" in op or "repeat_columns" in op:
            prefix = "'" + op["sheet"].replace("'", "''") + "'!"
            refs = []
            if "repeat_rows" in op:
                if not re.fullmatch(r"\$?[1-9][0-9]*:\$?[1-9][0-9]*", op["repeat_rows"]):
                    raise ValueError("repeat_rows không hợp lệ")
                refs.append(prefix + op["repeat_rows"])
            if "repeat_columns" in op:
                if not re.fullmatch(r"\$?[A-Z]+:\$?[A-Z]+", op["repeat_columns"]):
                    raise ValueError("repeat_columns không hợp lệ")
                refs.append(prefix + op["repeat_columns"])
            local_operation(
                p,
                {
                    "op": "defined_name",
                    "name": "_xlnm.Print_Titles",
                    "sheet": op["sheet"],
                    "formula": absolute_print_formula(",".join(refs)),
                },
            )
        attrs = {}
        for key, attr in [
            ("orientation", "orientation"),
            ("paper_size", "paperSize"),
            ("fit_width", "fitToWidth"),
            ("fit_height", "fitToHeight"),
        ]:
            if key in op:
                attrs[attr] = str(op[key])
        if attrs:
            old = get_element(raw, "pageSetup")
            if old is not None:
                attrs = {**dict(old.attrib), **attrs}
            raw = set_element(raw, "pageSetup", node("pageSetup", attrs))
            if "fit_width" in op or "fit_height" in op:
                pr = get_element(raw, "sheetPr")
                if pr is None:
                    pr = node("sheetPr")
                setup = pr.find(Q + "pageSetUpPr")
                if setup is None:
                    setup = node("pageSetUpPr")
                    pr.append(setup)
                setup.set("fitToPage", "1")
                raw = set_element(raw, "sheetPr", pr)
        if "margins" in op:
            allowed(op["margins"], {"left", "right", "top", "bottom", "header", "footer"})
            attrs = {k: str(v) for k, v in op["margins"].items()}
            raw = set_element(raw, "pageMargins", node("pageMargins", attrs))
    elif kind == "hyperlink":
        allowed(op, {"sheet", "cell", "target", "tooltip", "delete"}, {"cell"})
        coord(op["cell"])
        el = get_element(raw, "hyperlinks")
        if el is None:
            el = node("hyperlinks")
        for x in list(el):
            if x.get("ref") == op["cell"]:
                el.remove(x)
        if not op.get("delete"):
            target = op.get("target")
            if not isinstance(target, str) or not target:
                raise ValueError("Hyperlink thiếu target")
            attrs = {"ref": op["cell"]}
            if target.startswith("#"):
                attrs["location"] = target[1:]
            elif re.match(r"^(https?://|mailto:)", target, re.I):
                attrs["{" + REL + "}id"] = add_rel(p, part, target, "hyperlink", True)
            else:
                raise ValueError("Chỉ hỗ trợ hyperlink HTTPS/HTTP/mailto hoặc vị trí nội bộ")
            if "tooltip" in op:
                attrs["tooltip"] = str(op["tooltip"])
            el.append(node("hyperlink", attrs))
        raw = set_element(raw, "hyperlinks", el if len(el) else None)
    elif kind == "copy_range":
        allowed(op, {"sheet", "range", "destination", "target_sheet", "styles"}, {"range", "destination"})
        region = bounds(op["range"])
        dc, dr = coord(op["destination"])
        targetpart = p.sheet(op.get("target_sheet", op["sheet"]))
        strings = shared_strings(p)
        cells = {}
        if (region[2] - region[0] + 1) * (region[3] - region[1] + 1) > 1000000:
            raise ValueError("copy_range giới hạn 1 triệu ô mỗi operation")
        namespaces = worksheet_namespaces(raw)
        for match in ROW.finditer(raw):
            if not region[1] <= int(match[1]) <= region[3]:
                continue
            for c in fragment(match[0], namespaces):
                if c.tag != Q + "c":
                    continue
                cc, rr = coord(c.get("r"))
                if region[0] <= cc <= region[2]:
                    cells[(cc, rr)] = c
        changes = {}
        for rr in range(region[1], region[3] + 1):
            for cc in range(region[0], region[2] + 1):
                address = col_name(dc + cc - region[0]) + str(dr + rr - region[1])
                coord(address)
                source = cells.get((cc, rr))
                f = source.find(Q + "f") if source is not None else None
                value = (
                    {"formula": translate_formula(f.text or "", dc - region[0], dr - region[1])}
                    if f is not None
                    else {"value": cell_value(source, strings)}
                )
                if op.get("styles", True):
                    value["style"] = int(source.get("s", "0")) if source is not None else 0
                changes[address] = value
        targetraw = p.read(targetpart)
        if re.search(rb'<f\b[^>]*\bt="(?:shared|array|dataTable)"', targetraw):
            raise ValueError("Đích copy_range có shared/array/dataTable formula")
        targetraw = patch_cells(targetraw, changes)
        if targetpart == part:
            raw = targetraw
        else:
            p.put(targetpart, targetraw)
        data = True
    elif kind in {
        "update_table",
        "remove_table",
        "update_chart",
        "remove_chart",
        "replace_image",
        "remove_image",
        "remove_comment",
    }:
        raw, data = existing_object(p, part, raw, op)
    elif kind in {"table", "chart", "image", "comment"}:
        raw = object_operation(p, part, raw, op)
        if kind == "table":
            data = True
    else:
        raise ValueError("Excel operation không hỗ trợ: " + str(kind))
    p.put(part, raw)
    return data


def next_part(p, prefix, suffix):
    n = 1
    while p.has(prefix + str(n) + suffix):
        n += 1
    return prefix + str(n) + suffix, n


def object_operation(p, part, raw, op):
    kind = op["op"]
    if kind == "table":
        allowed(op, {"sheet", "range", "name", "headers", "style"}, {"range", "name"})
        a, r, b, r2 = bounds(op["range"])
        name = op["name"]
        if not re.fullmatch("[A-Za-z_][A-Za-z0-9_]*", name) or CELL.fullmatch(name):
            raise ValueError("Tên table không hợp lệ")
        for n in p.z.namelist() + list(p.changed):
            if (
                n.startswith("xl/tables/")
                and n.endswith(".xml")
                and xml(p.read(n)).get("name").casefold() == name.casefold()
            ):
                raise ValueError("Tên table đã tồn tại")
        namespaces = worksheet_namespaces(raw)
        row = next((fragment(m[0], namespaces) for m in ROW.finditer(raw) if int(m[1]) == r), None)
        cells = {c.get("r"): c for c in row} if row is not None else {}
        for col in range(a, b + 1):
            cell = cells.get(col_name(col) + str(r))
            if cell is not None and cell.find(Q + "f") is not None:
                raise ValueError("Không ghi tiêu đề table lên ô có công thức")
        headers = op.get("headers")
        if headers is None:
            strings = shared_strings(p)
            headers = [
                str(cell_value(cells.get(col_name(c) + str(r)), strings) or "Column" + str(c - a + 1))
                for c in range(a, b + 1)
            ]
        if (
            not isinstance(headers, list)
            or len(headers) != b - a + 1
            or len(set(headers)) != len(headers)
            or any(not isinstance(h, str) or not h for h in headers)
        ):
            raise ValueError("Headers table phải duy nhất và khớp số cột")
        raw = patch_cells(raw, {col_name(a + i) + str(r): h for i, h in enumerate(headers)})
        path, n = next_part(p, "xl/tables/table", ".xml")
        tableid = (
            max(
                [0]
                + [
                    int(xml(p.read(name)).get("id"))
                    for name in set(p.z.namelist() + list(p.changed))
                    if name.startswith("xl/tables/") and name.endswith(".xml") and name not in p.removed
                ]
            )
            + 1
        )
        root = node(
            "table",
            {
                "id": str(tableid),
                "name": name,
                "displayName": name,
                "ref": op["range"],
                "totalsRowShown": "0",
            },
        )
        root.append(node("autoFilter", {"ref": op["range"]}))
        cols = node("tableColumns", {"count": str(len(headers))})
        for i, h in enumerate(headers, 1):
            cols.append(node("tableColumn", {"id": str(i), "name": h}))
        root.append(cols)
        root.append(
            node(
                "tableStyleInfo",
                {
                    "name": op.get("style", "TableStyleMedium2"),
                    "showFirstColumn": "0",
                    "showLastColumn": "0",
                    "showRowStripes": "1",
                    "showColumnStripes": "0",
                },
            )
        )
        p.put(path, dump(root))
        content_type(p, path, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml")
        rid = add_rel(p, part, "../tables/" + posixpath.basename(path), "table")
        el = get_element(raw, "tableParts")
        if el is None:
            el = node("tableParts")
        el.append(node("tablePart", {"{" + REL + "}id": rid}))
        el.set("count", str(len(el)))
        return set_element(raw, "tableParts", el)
    if kind == "comment":
        return add_comment(p, part, raw, op)
    return add_drawing(p, part, raw, op)


def add_comment(p, part, raw, op):
    allowed(op, {"sheet", "cell", "text", "author"}, {"cell", "text"})
    coord(op["cell"])
    if (
        not isinstance(op["text"], str)
        or len(op["text"]) > 32767
        or re.search("[\x00-\x08\x0b\x0c\x0e-\x1f]", op["text"])
    ):
        raise ValueError("Comment text không hợp lệ")
    relpath = posixpath.dirname(part) + "/_rels/" + posixpath.basename(part) + ".rels"
    root = None
    path = None
    if p.has(relpath):
        for rel in xml(p.read(relpath)):
            if rel.get("Type") == REL + "/comments":
                path = posixpath.normpath(posixpath.dirname(part) + "/" + rel.get("Target"))
                root = xml(p.read(path))
    if root is None:
        path, n = next_part(p, "xl/comments/comment", ".xml")
        root = node("comments")
        root.append(node("authors"))
        root.append(node("commentList"))
        add_rel(p, part, "../comments/" + posixpath.basename(path), "comments")
        content_type(p, path, "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml")
    authors = root.find(Q + "authors")
    author = op.get("author", "Office Toolkit")
    names = [x.text for x in authors]
    if author not in names:
        authors.append(node("author", text=author))
        names.append(author)
    comments = root.find(Q + "commentList")
    for x in list(comments):
        if x.get("ref") == op["cell"]:
            comments.remove(x)
    c = node("comment", {"ref": op["cell"], "authorId": str(names.index(author))})
    text = node("text")
    text.append(node("t", text=op["text"]))
    c.append(text)
    comments.append(c)
    p.put(path, dump(root))
    # VML tạo hình note để Excel hiển thị, không chạm drawing đang có.
    legacy = get_element(raw, "legacyDrawing")
    if legacy is None:
        vpath, n = next_part(p, "xl/drawings/vmlDrawing", ".vml")
        rid = add_rel(p, part, "../drawings/" + posixpath.basename(vpath), "vmlDrawing")
        raw = set_element(raw, "legacyDrawing", node("legacyDrawing", {"{" + REL + "}id": rid}))
        vml = b'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype></xml>'
        p.put(vpath, vml)
        types = xml(p.read("[Content_Types].xml"))
        if not any(x.get("Extension") == "vml" for x in types):
            E.SubElement(
                types,
                "{" + CT + "}Default",
                {
                    "Extension": "vml",
                    "ContentType": "application/vnd.openxmlformats-officedocument.vmlDrawing",
                },
            )
            p.put("[Content_Types].xml", dump(types))
    else:
        rid = legacy.get("{" + REL + "}id")
        rels = xml(p.read(relpath))
        target = next(x.get("Target") for x in rels if x.get("Id") == rid)
        vpath = posixpath.normpath(posixpath.dirname(part) + "/" + target)
    vroot = xml(p.read(vpath))
    vn = "urn:schemas-microsoft-com:vml"
    xn = "urn:schemas-microsoft-com:office:excel"
    cc, rr = coord(op["cell"])
    for shape in list(vroot):
        cd = shape.find("{" + xn + "}ClientData")
        if (
            cd is not None
            and cd.findtext("{" + xn + "}Row") == str(rr - 1)
            and cd.findtext("{" + xn + "}Column") == str(cc - 1)
        ):
            vroot.remove(shape)
    shape = E.SubElement(
        vroot,
        "{" + vn + "}shape",
        {
            "id": "_x0000_s" + str(1025 + len(vroot)),
            "type": "#_x0000_t202",
            "style": "position:absolute;width:144pt;height:79pt;visibility:hidden",
            "fillcolor": "#ffffe1",
        },
    )
    E.SubElement(shape, "{" + vn + "}textbox", {"style": "mso-direction-alt:auto"})
    cd = E.SubElement(shape, "{" + xn + "}ClientData", {"ObjectType": "Note"})
    for tag, value in [
        ("MoveWithCells", None),
        ("SizeWithCells", None),
        ("AutoFill", "False"),
        ("Row", rr - 1),
        ("Column", cc - 1),
    ]:
        x = E.SubElement(cd, "{" + xn + "}" + tag)
        x.text = None if value is None else str(value)
    p.put(vpath, dump(vroot))
    return raw


def image_payload(source):
    source = Path(source)
    if source.stat().st_size > 32 * 1024**2:
        raise ValueError("Ảnh tối đa 32 MiB")
    data = source.read_bytes()
    ext = source.suffix.lower().lstrip(".")
    if ext not in ("png", "jpg", "jpeg"):
        raise ValueError("Chỉ hỗ trợ PNG/JPEG")
    try:
        from PIL import Image

        with Image.open(io.BytesIO(data)) as image:
            if image.format != ("PNG" if ext == "png" else "JPEG"):
                raise ValueError("Định dạng ảnh không khớp extension")
            image.verify()
    except (OSError, ValueError) as e:
        raise ValueError("Ảnh không hợp lệ: " + str(e)) from e
    return data, ext


def add_drawing(p, part, raw, op):
    kind = op["op"]
    common = {"sheet", "cell", "width", "height"}
    if kind == "image":
        allowed(op, common | {"path"}, {"cell", "path"})
    else:
        allowed(op, common | {"type", "title", "series", "legend"}, {"cell", "series"})
    c, r = coord(op["cell"])
    width = op.get("width", 640)
    height = op.get("height", 360)
    if not all(isinstance(x, (int, float)) and 0 < x <= 10000 for x in [width, height]):
        raise ValueError("Kích thước drawing không hợp lệ")
    dn = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    an = "http://schemas.openxmlformats.org/drawingml/2006/main"
    cn = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    existing = get_element(raw, "drawing")
    if existing is None:
        path, n = next_part(p, "xl/drawings/drawing", ".xml")
        drawing = E.Element("{" + dn + "}wsDr", nsmap={"xdr": dn, "a": an})
        rid = add_rel(p, part, "../drawings/" + posixpath.basename(path), "drawing")
        raw = set_element(raw, "drawing", node("drawing", {"{" + REL + "}id": rid}))
        content_type(p, path, "application/vnd.openxmlformats-officedocument.drawing+xml")
    else:
        relpath = posixpath.dirname(part) + "/_rels/" + posixpath.basename(part) + ".rels"
        target = next(
            x.get("Target") for x in xml(p.read(relpath)) if x.get("Id") == existing.get("{" + REL + "}id")
        )
        path = posixpath.normpath(posixpath.dirname(part) + "/" + target)
        drawing = xml(p.read(path))
    anchor = E.SubElement(drawing, "{" + dn + "}oneCellAnchor")
    start = E.SubElement(anchor, "{" + dn + "}from")
    for tag, value in [("col", c - 1), ("colOff", 0), ("row", r - 1), ("rowOff", 0)]:
        E.SubElement(start, "{" + dn + "}" + tag).text = str(value)
    E.SubElement(anchor, "{" + dn + "}ext", {"cx": str(round(width * 9525)), "cy": str(round(height * 9525))})
    ident = max([0] + [int(x.get("id", "0")) for x in drawing.iter() if E.QName(x).localname == "cNvPr"]) + 1
    if kind == "image":
        data, ext = image_payload(op["path"])
        image, n = next_part(p, "xl/media/image", "." + ext)
        p.put(image, data)
        content_type(p, image, "image/png" if ext == "png" else "image/jpeg")
        rid = add_rel(p, path, "../media/" + posixpath.basename(image), "image")
        pic = E.SubElement(anchor, "{" + dn + "}pic")
        nv = E.SubElement(pic, "{" + dn + "}nvPicPr")
        E.SubElement(nv, "{" + dn + "}cNvPr", {"id": str(ident), "name": "Image " + str(ident)})
        E.SubElement(nv, "{" + dn + "}cNvPicPr")
        fill = E.SubElement(pic, "{" + dn + "}blipFill")
        E.SubElement(fill, "{" + an + "}blip", {"{" + REL + "}embed": rid})
        stretch = E.SubElement(fill, "{" + an + "}stretch")
        E.SubElement(stretch, "{" + an + "}fillRect")
        sp = E.SubElement(pic, "{" + dn + "}spPr")
        geom = E.SubElement(sp, "{" + an + "}prstGeom", {"prst": "rect"})
        E.SubElement(geom, "{" + an + "}avLst")
    else:
        typ = op.get("type", "bar")
        if typ not in ("bar", "column", "line", "pie"):
            raise ValueError("Chart type chỉ hỗ trợ bar/column/line/pie")
        series = op["series"]
        if not isinstance(series, list) or not series:
            raise ValueError("Chart cần ít nhất một series")
        chart, n = next_part(p, "xl/charts/chart", ".xml")
        root = E.Element("{" + cn + "}chartSpace", nsmap={"c": cn, "a": an})
        ch = E.SubElement(root, "{" + cn + "}chart")

        def sub(parent, tag, attrs=None, text=None):
            x = E.SubElement(parent, "{" + cn + "}" + tag, attrs or {})
            x.text = text
            return x

        if "title" in op:
            title = sub(ch, "title")
            tx = sub(title, "tx")
            rich = E.SubElement(tx, "{" + cn + "}rich")
            E.SubElement(rich, "{" + an + "}bodyPr")
            E.SubElement(rich, "{" + an + "}lstStyle")
            pp = E.SubElement(rich, "{" + an + "}p")
            run = E.SubElement(pp, "{" + an + "}r")
            E.SubElement(run, "{" + an + "}t").text = str(op["title"])
        plot = sub(ch, "plotArea")
        sub(plot, "layout")
        ct = sub(plot, "barChart" if typ in ("bar", "column") else typ + "Chart")
        if typ in ("bar", "column"):
            sub(ct, "barDir", {"val": "bar" if typ == "bar" else "col"})
            sub(ct, "grouping", {"val": "clustered"})
        elif typ == "line":
            sub(ct, "grouping", {"val": "standard"})
        for i, s in enumerate(series):
            allowed(s, {"name", "values", "categories"}, {"values"})
            ser = sub(ct, "ser")
            sub(ser, "idx", {"val": str(i)})
            sub(ser, "order", {"val": str(i)})
            if "name" in s:
                sub(sub(ser, "tx"), "v", text=str(s["name"]))
            if "categories" in s:
                sub(sub(sub(ser, "cat"), "strRef"), "f", text=str(s["categories"]).lstrip("="))
            sub(sub(sub(ser, "val"), "numRef"), "f", text=str(s["values"]).lstrip("="))
        if typ != "pie":
            for aid in ("123456", "123457"):
                sub(ct, "axId", {"val": aid})
            for tag, aid, cross, pos in [
                ("catAx", "123456", "123457", "b"),
                ("valAx", "123457", "123456", "l"),
            ]:
                ax = sub(plot, tag)
                sub(ax, "axId", {"val": aid})
                sc = sub(ax, "scaling")
                sub(sc, "orientation", {"val": "minMax"})
                sub(ax, "axPos", {"val": pos})
                sub(ax, "crossAx", {"val": cross})
                sub(ax, "crosses", {"val": "autoZero"})
        if op.get("legend", True):
            leg = sub(ch, "legend")
            sub(leg, "legendPos", {"val": "r"})
        sub(ch, "plotVisOnly", {"val": "1"})
        p.put(chart, dump(root))
        content_type(p, chart, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml")
        rid = add_rel(p, path, "../charts/" + posixpath.basename(chart), "chart")
        frame = E.SubElement(anchor, "{" + dn + "}graphicFrame", {"macro": ""})
        nv = E.SubElement(frame, "{" + dn + "}nvGraphicFramePr")
        E.SubElement(nv, "{" + dn + "}cNvPr", {"id": str(ident), "name": "Chart " + str(ident)})
        E.SubElement(nv, "{" + dn + "}cNvGraphicFramePr")
        xf = E.SubElement(frame, "{" + dn + "}xfrm")
        E.SubElement(xf, "{" + an + "}off", {"x": "0", "y": "0"})
        E.SubElement(xf, "{" + an + "}ext", {"cx": "0", "cy": "0"})
        graphic = E.SubElement(frame, "{" + an + "}graphic")
        gd = E.SubElement(graphic, "{" + an + "}graphicData", {"uri": cn})
        E.SubElement(gd, "{" + cn + "}chart", {"{" + REL + "}id": rid})
    E.SubElement(anchor, "{" + dn + "}clientData")
    p.put(path, dump(drawing))
    return raw


def scan_cells(p, part):
    formula_tag, value_tag = Q + "f", Q + "v"
    strings = shared_strings(p)
    with io.BytesIO(p.read(part)) if part in p.changed else p.z.open(part) as stream:
        for event, c in E.iterparse(
            stream, events=("end",), tag=Q + "c", resolve_entities=False, no_network=True
        ):
            # Dùng chung nút giá trị cho giải mã và kiểm tra cache.
            f = v = None
            for child in c:
                if child.tag == formula_tag:
                    if f is not None:
                        raise ValueError("Một ô có nhiều công thức")
                    f = child
                elif child.tag == value_tag:
                    if v is not None:
                        raise ValueError("Một ô có nhiều giá trị")
                    v = child
            typ = c.get("t")
            yield (
                c.get("r"),
                _value(c, typ, v, strings),
                (f.text or "") if f is not None else None,
                typ,
                v is not None and (v.text is not None or typ == "str"),
            )
            c.clear()
            while c.getprevious() is not None:
                del c.getparent()[0]


def inspect(source: Path) -> dict:
    p = Package(source)
    try:
        result = []
        for name, part in p.sheets().items():
            count = formulas = 0
            errors = []
            maxr = maxc = 0
            for address, value, formula, typ, cache in scan_cells(p, part):
                c, r = coord(address)
                maxc = max(maxc, c)
                maxr = max(maxr, r)
                count += 1
                if formula is not None:
                    formulas += 1
                if typ == "e":
                    errors.append({"cell": address, "error": value})
            result.append(
                {
                    "name": name,
                    "part": part,
                    "cells": count,
                    "formulas": formulas,
                    "rows": maxr,
                    "columns": maxc,
                    "formula_errors": errors,
                }
            )
        return {"format": "xlsx", "sheets": result, "bytes": Path(source).stat().st_size}
    finally:
        p.close()


def _runtime():
    soffice = os.environ.get("OFFICE_SOFFICE") or shutil.which("soffice")
    pinned = Path.home() / ".local/share/libreoffice/current/program/soffice"
    if not os.environ.get("OFFICE_SOFFICE") and pinned.is_file():
        soffice = str(pinned)
    if not soffice:
        raise ValueError("Thiếu LibreOffice; đặt OFFICE_SOFFICE")
    python = os.environ.get("OFFICE_UNO_PYTHON")
    if not python:
        candidate = Path(soffice).resolve().parent / "python"
        if candidate.is_file():
            python = str(candidate)
        elif Path("/usr/bin/python3").is_file():
            python = "/usr/bin/python3"
    if not python:
        raise ValueError("Thiếu Python có UNO; đặt OFFICE_UNO_PYTHON")
    return str(soffice), python


def date1904(p):
    pr = xml(p.read("xl/workbook.xml")).find(Q + "workbookPr")
    return pr is not None and pr.get("date1904") in ("1", "true")


def sheet_relationships(p, part):
    path = str(Path(part).parent / "_rels" / (Path(part).name + ".rels"))
    root = xml(p.read(path)) if p.has(path) else E.Element("{" + PKG + "}Relationships")
    return path, root


def hyperlink_metadata(p, part):
    _, rels = sheet_relationships(p, part)
    targets = {r.get("Id"): dict(r.attrib) for r in rels if r.get("Type") == REL + "/hyperlink"}
    links = get_element(p.read(part), "hyperlinks")
    result = []
    for link in links if links is not None else []:
        # Kiểm tra cả vùng nhiều ô; nguyên hàng/cột và ref sai vẫn bị từ chối.
        map_reference(link.get("ref", ""), dict(op="insert_rows", index=1048577))
        rid = link.get("{" + REL + "}id")
        if rid and rid not in targets:
            raise ValueError("Hyperlink thiếu relationship: " + link.get("ref", ""))
        result.append((copy.deepcopy(link), targets.get(rid)))
    return result


def restore_hyperlinks(p, part, links):
    path, rels = sheet_relationships(p, part)
    for rel in list(rels):
        if rel.get("Type") == REL + "/hyperlink":
            rels.remove(rel)
    used = {r.get("Id") for r in rels}
    root = node("hyperlinks")
    for link, target in links:
        link = copy.deepcopy(link)
        if target is not None:
            index = 1
            while "rId" + str(index) in used:
                index += 1
            rid = "rId" + str(index)
            used.add(rid)
            E.SubElement(rels, "{" + PKG + "}Relationship", {**target, "Id": rid})
            link.set("{" + REL + "}id", rid)
        root.append(link)
    if p.has(path) or len(rels):
        p.put(path, dump(rels))
    p.put(part, set_element(p.read(part), "hyperlinks", root if len(root) else None))


def related_parts(p, part, kind):
    import posixpath

    _, rels = sheet_relationships(p, part)
    return [posixpath.normpath(posixpath.join(posixpath.dirname(part), r.get("Target")))
            if not r.get("Target").startswith("/") else r.get("Target").lstrip("/")
            for r in rels if r.get("Type") == REL + "/" + kind and r.get("TargetMode") != "External"]


def comment_text(comment):
    return "".join("".join(comment.itertext()).split())


def comment_metadata(p, part):
    result = {}
    for path in related_parts(p, part, "comments"):
        root = xml(p.read(path))
        authors = root.find(Q + "authors")
        for comment in root.findall(f"{Q}commentList/{Q}comment"):
            result[comment.get("ref")] = (comment_text(comment), authors[int(comment.get("authorId"))].text or "")
    return result


def restore_comment_authors(p, part, comments):
    seen = set()
    for path in related_parts(p, part, "comments"):
        root = xml(p.read(path))
        authors = root.find(Q + "authors")
        names = [a.text or "" for a in authors]
        for comment in root.findall(f"{Q}commentList/{Q}comment"):
            seen.add(comment.get("ref"))
            saved = comments.get(comment.get("ref"))
            if saved is not None:
                if comment_text(comment) != saved[0]:
                    raise ValueError("UNO đổi nội dung legacy comment đã ánh xạ; từ chối kết quả")
                if saved[1] not in names:
                    names.append(saved[1])
                    author = node("author")
                    author.text = saved[1]
                    authors.append(author)
                comment.set("authorId", str(names.index(saved[1])))
        p.put(path, dump(root))
    if set(comments) - seen:
        raise ValueError("UNO làm mất legacy comment đã ánh xạ; từ chối kết quả")


CHART_Q = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"


def chart_parts(p, part):
    return [chart for drawing in related_parts(p, part, "drawing")
            for chart in related_parts(p, drawing, "chart")]


def chart_metadata(p, part):
    charts = []
    for path in chart_parts(p, part):
        series = []
        for ser in xml(p.read(path)).iter(CHART_Q + "ser"):
            tx = ser.find(CHART_Q + "tx")
            value = tx.find(CHART_Q + "v") if tx is not None else None
            formulas = [f.text or "" for f in ser.iter(CHART_Q + "f")
                        if tx is None or tx not in f.iterancestors()]
            series.append(dict(kind=ser.getparent().tag, formulas=formulas,
                               literal=(value.text or "") if value is not None else None))
        charts.append(series)
    return charts


def chart_signature(series):
    def canonical(formula):
        sheet, sep, ref = formula.lstrip("=").rpartition("!")
        if not sep:
            ref = formula.lstrip("=")
        if sheet.startswith("'") and sheet.endswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
        # $ là ký tự hợp lệ trong tên sheet; chỉ bỏ dấu tuyệt đối trên địa chỉ.
        if _A1_REF.fullmatch(ref) or re.fullmatch(r"\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[0-9]+:\$?[0-9]+", ref, re.I):
            ref = ref.replace("$", "")
        return sheet.casefold(), ref.casefold()
    return tuple((s["kind"], tuple(canonical(f) for f in s["formulas"])) for s in series)


def restore_chart_literals(p, part, saved):
    paths = chart_parts(p, part)
    actual = chart_metadata(p, part)
    for series in saved:
        if not any(s["literal"] is not None for s in series):
            continue
        signature = chart_signature(series)
        if len(set(signature)) != len(signature):
            raise ValueError("Không xác định duy nhất chart series để khôi phục tên")
        matches = [i for i, other in enumerate(actual) if chart_signature(other) == signature]
        if len(matches) != 1 or sum(chart_signature(s) == signature for s in saved) != 1:
            raise ValueError("Không xác định duy nhất chart để khôi phục tên series")
        root = xml(p.read(paths[matches[0]]))
        for ser, state in zip(root.iter(CHART_Q + "ser"), series):
            if state["literal"] is None:
                continue
            tx = ser.find(CHART_Q + "tx")
            if tx is None:
                tx = E.Element(CHART_Q + "tx")
                # c:tx đứng sau c:idx/c:order và trước các phần tử dữ liệu/style.
                ser.insert(2, tx)
            for child in list(tx):
                tx.remove(child)
            E.SubElement(tx, CHART_Q + "v").text = state["literal"]
        p.put(paths[matches[0]], dump(root))


def absolute_print_formula(formula):
    from openpyxl.formula.tokenizer import Tokenizer

    tokens = Tokenizer("=" + formula.lstrip("=")).items
    for token in tokens:
        if token.type == "OPERAND" and token.subtype == "RANGE":
            prefix, sep, ref = token.value.rpartition("!")
            if not sep:
                raise ValueError("Vùng in cần tham chiếu sheet tường minh: " + token.value)
            parts = []
            for address in ref.split(":"):
                m = re.fullmatch(r"\$?([A-Z]{1,3})?(?:\$?([1-9][0-9]*))?", address)
                if not m or not any(m.groups()):
                    raise ValueError("Vùng in chưa hỗ trợ: " + token.value)
                if m[1]:
                    col_num(m[1])
                if m[2] and int(m[2]) > 1048576:
                    raise ValueError("Vùng in vượt giới hạn hàng")
                parts.append(("$" + m[1] if m[1] else "") + ("$" + m[2] if m[2] else ""))
            token.value = prefix + "!" + ":".join(parts)
        elif token.value != "," and token.type != "WHITE-SPACE":
            raise ValueError("Công thức vùng in chưa hỗ trợ: " + formula)
    return "".join(t.value for t in tokens)


def normalize_print_names(p):
    workbook = xml(p.read("xl/workbook.xml"))
    changed = False
    for name in workbook.findall(f"{Q}definedNames/{Q}definedName"):
        if name.get("name") in ("_xlnm.Print_Area", "_xlnm.Print_Titles") and name.text:
            try:
                normalized = absolute_print_formula(name.text)
            except ValueError:
                continue  # Vùng in động hoặc #REF! có sẵn: giữ nguyên.
            if normalized != name.text:
                name.text = normalized
                changed = True
    if changed:
        p.put("xl/workbook.xml", dump(workbook))
    return changed


def map_axis(lo, hi, op, *, expand=True, overwrite=False, clip=False, span=None):
    """Ánh xạ một đoạn 1-based; dùng chung cho tham chiếu và thuộc tính hàng/cột."""
    kind = op["op"]
    limit = 1048576 if kind.endswith("rows") else 16384
    span = lo != hi if span is None else span
    # Coverage kích thước (expand=False) cần giữ khoảng trống vừa chèn/xóa.
    edge = expand and span and hi == limit
    if edge and lo == 1 and kind.startswith(("insert_", "delete_")):
        return [(lo, hi)]
    count = op.get("count", 1)
    start = op.get("index", op.get("start"))
    if kind.startswith("insert_"):
        if hi < start:
            return [(lo, hi)]
        if lo >= start:
            result = [(lo + count, hi + count)]
        elif expand:
            result = [(lo, hi + count)]
        else:
            result = [(lo, start - 1), (start + count, hi + count)]
    elif kind.startswith("delete_"):
        end = start + count - 1
        result = []
        if lo < start:
            result.append((lo, min(hi, start - 1)))
        if hi > end:
            result.append((max(lo, end + 1) - count, hi - count))
    elif kind.startswith("move_"):
        end = start + count - 1
        dest = op["destination"]
        cuts = sorted({lo, hi + 1, start, end + 1, dest, dest + count})
        result = []
        for a, b in zip(cuts, cuts[1:]):
            if lo <= a <= hi:
                if start <= a <= end:
                    result.append((a + dest - start, b - 1 + dest - start))
                elif not overwrite or not dest <= a < dest + count:
                    result.append((a, b - 1))
    else:
        return [(lo, hi)]
    if edge and kind.startswith("insert_"):
        result = [(a, min(b, limit)) for a, b in result]
    if clip:
        result = [(a, min(b, limit)) for a, b in result if a <= limit]
    elif any(a > limit or b > limit for a, b in result):
        raise ValueError("Ánh xạ cấu trúc vượt giới hạn worksheet")
    merged = []
    for a, b in sorted(result):
        if merged and a <= merged[-1][1] + 1:
            merged[-1] = (merged[-1][0], max(b, merged[-1][1]))
        else:
            merged.append((a, b))
    return merged


_A1_REF = re.compile(r"(\$?)([A-Z]{1,3})(\$?)([1-9][0-9]*)(?::(\$?)([A-Z]{1,3})(\$?)([1-9][0-9]*))?$", re.I)


def map_reference(ref, op, *, overwrite=False):
    match = _A1_REF.fullmatch(ref)
    if not match:
        raise ValueError("Tham chiếu cấu trúc chưa hỗ trợ: " + ref)
    bounds(ref.replace("$", "").upper())
    ca, a, ra, r = match.group(1, 2, 3, 4)
    cb, b, rb, t = match.group(5, 6, 7, 8) if match[6] else (ca, a, ra, r)
    x, y, z, w = col_num(a.upper()), int(r), col_num(b.upper()), int(t)
    rows = op["op"].endswith("rows")
    pieces = map_axis(y if rows else x, w if rows else z, op, overwrite=overwrite,
                      span=match[6] is not None)
    refs = []
    for lo, hi in pieces:
        first = ca + col_name(x if rows else lo) + ra + str(lo if rows else y)
        last = cb + col_name(z if rows else hi) + rb + str(hi if rows else w)
        refs.append(first + ":" + last if first != last else first)
    return refs


def map_validation_formula(formula, sheet, op):
    from openpyxl.formula.tokenizer import Tokenizer, TokenizerError

    leading = formula.startswith("=")
    try:
        tokens = Tokenizer(formula if leading else "=" + formula).items
    except TokenizerError as e:
        raise ValueError("Không ánh xạ được công thức validation: " + formula) from e
    for token in tokens:
        if token.type != "OPERAND" or token.subtype != "RANGE":
            continue
        value = token.value
        qualifier, sep, ref = value.rpartition("!")
        if op["op"] in ("rename_sheet", "delete_sheet") and value.endswith("!#REF!"):
            # Dấu ! cuối thuộc mã lỗi, không phải dấu phân cách tên sheet.
            qualifier, sep, ref = value[:-len("#REF!")].rpartition("!")
            ref += "#REF!"
        address = _A1_REF.fullmatch(ref if sep else value)
        relative = address and not (address[1] and address[3] and (
            not address[6] or (address[5] and address[7])))
        if op["op"].startswith("move_") and sheet == op.get("sheet") and relative:
            raise ValueError("Move với công thức validation tương đối chưa hỗ trợ: " + value)
        owner = qualifier[1:-1].replace("''", "'") if qualifier.startswith("'") else qualifier
        target = owner if sep else sheet
        if target.casefold() != str(op.get("sheet", "")).casefold():
            continue
        kind = op["op"]
        if kind in ("rename_sheet", "delete_sheet"):
            if sep:
                token.value = ("'" + op["name"].replace("'", "''") + "'!" + ref
                               if kind == "rename_sheet" else "#REF!")
        elif kind.endswith(("rows", "columns")):
            ref = ref if sep else value
            if not _A1_REF.fullmatch(ref):
                # Tên vùng không chứa địa chỉ được engine cập nhật trong definedNames.
                if re.fullmatch(r"[A-Za-z_\\][\w.\\]*", ref):
                    continue
                whole = r"\$?[A-Z]{1,3}:\$?[A-Z]{1,3}" if kind.endswith("rows") else r"\$?[0-9]+:\$?[0-9]+"
                if re.fullmatch(whole, ref, re.I):
                    continue  # Nguyên cột không đổi khi sửa hàng, và ngược lại.
                raise ValueError("Validation có tham chiếu chưa hỗ trợ: " + value)
            if kind.startswith("move_") and relative:
                raise ValueError("Move với công thức validation tương đối chưa hỗ trợ: " + value)
            if kind.startswith("move_"):
                x, y, z, w = bounds(ref.replace("$", "").upper())
                lo, hi = (y, w) if kind.endswith("rows") else (x, z)
                start, end = op["start"], op["start"] + op["count"] - 1
                if lo <= end and start <= hi and not start <= lo <= hi <= end:
                    raise ValueError("Move giao một phần vùng nguồn validation; từ chối: " + value)
            mapped = map_reference(ref, op)
            if len(mapped) > 1:
                raise ValueError("Move tách vùng nguồn validation; từ chối: " + value)
            token.value = (qualifier + "!" if sep else "") + mapped[0] if mapped else "#REF!"
    result = "".join(t.value for t in tokens)
    return "=" + result if leading else result


ROW_DIMENSIONS = {"ht", "customHeight", "hidden", "outlineLevel", "collapsed", "thickTop", "thickBot"}
COL_DIMENSIONS = {"width", "customWidth", "hidden", "outlineLevel", "collapsed", "bestFit"}


def dimension_metadata(raw):
    namespaces = worksheet_namespaces(raw)
    rows = {}
    for match in ROW.finditer(raw):
        row = fragment(match[0], namespaces)
        attrs = {k: v for k, v in row.attrib.items() if k in ROW_DIMENSIONS}
        if attrs:
            rows[int(row.get("r"))] = attrs
    cols = {}
    columns = get_element(raw, "cols")
    if columns is not None:
        for col in columns:
            attrs = {k: v for k, v in col.attrib.items() if k in COL_DIMENSIONS}
            if attrs:
                for index in range(int(col.get("min")), int(col.get("max")) + 1):
                    cols[index] = attrs.copy()
    return dict(rows=rows, columns=cols, original_rows=[(1, 1048576)],
                original_columns=[(1, 16384)], format=get_element(raw, "sheetFormatPr"))


def map_dimensions(state, op):
    axis = "rows" if op["op"].endswith("rows") else "columns"
    if op["op"].startswith("move_"):
        start, end = op["start"], op["start"] + op["count"] - 1
        cursor = start
        for a, b in sorted(state["original_" + axis]):
            if a > cursor:
                break
            cursor = max(cursor, b + 1)
        if cursor <= end:
            raise ValueError("Move hàng/cột vừa tạo trong cùng batch chưa bảo toàn kích thước; từ chối")
    mapped = {}
    for index, attrs in state[axis].items():
        for a, b in map_axis(index, index, op, expand=False, overwrite=True, clip=True):
            mapped[a] = attrs
    state[axis] = mapped
    coverage = [piece for a, b in state["original_" + axis]
                for piece in map_axis(a, b, op, expand=False, overwrite=True, clip=True)]
    if op["op"].startswith("move_"):
        # Nguồn move trở về mặc định; chỉ hàng/cột mới chèn giữ metadata engine.
        coverage.append((op["start"], op["start"] + op["count"] - 1))
    elif op["op"].startswith("delete_"):
        # Phần cuối mới sinh do xóa phải trở về mặc định, không giữ kích thước UNO.
        limit = 1048576 if axis == "rows" else 16384
        coverage.append((limit - op.get("count", 1) + 1, limit))
    state["original_" + axis] = coverage


def restore_dimensions(raw, state):
    namespaces = worksheet_namespaces(raw)
    def original(axis, index):
        return any(a <= index <= b for a, b in state["original_" + axis])

    missing = iter(sorted(state["rows"]))
    pending = next(missing, None)

    def empty_row(index):
        return frag_dump(node("row", {"r": str(index), **state["rows"][index]}))

    def restore_row(match):
        nonlocal pending
        index = int(match[1])
        prefix = []
        while pending is not None and pending < index:
            prefix.append(empty_row(pending))
            pending = next(missing, None)
        if pending == index:
            pending = next(missing, None)
        row = fragment(match[0], namespaces)
        if not original("rows", index):
            # Hàng mới chèn cạnh hàng ẩn không được ẩn theo.
            if row.attrib.pop("hidden", "0") in ("1", "true"):
                return b"".join(prefix) + frag_dump(row)
            return b"".join(prefix) + match[0]
        for key in ROW_DIMENSIONS:
            row.attrib.pop(key, None)
        row.attrib.update(state["rows"].get(index, {}))
        # Không xóa hàng có style/ô/thuộc tính khác.
        data = b"" if len(row) == 0 and set(row.attrib) == {"r"} else frag_dump(row)
        return b"".join(prefix) + data

    raw = ROW.sub(restore_row, raw)
    tail = []
    while pending is not None:
        tail.append(empty_row(pending))
        pending = next(missing, None)
    if tail:
        if b"</sheetData>" in raw:
            raw = raw.replace(b"</sheetData>", b"".join(tail) + b"</sheetData>", 1)
        else:
            raw = re.sub(rb"<sheetData\b[^>]*/>", lambda m: b"<sheetData>" + b"".join(tail) + b"</sheetData>", raw, count=1)
    columns = get_element(raw, "cols")
    engine = {}
    if columns is not None:
        for col in columns:
            for index in range(int(col.get("min")), int(col.get("max")) + 1):
                engine[index] = {k: v for k, v in col.attrib.items() if k not in ("min", "max")}
    result = node("cols")
    last = None
    for index in sorted(set(engine) | set(state["columns"])):
        attrs = engine.get(index, {}).copy()
        if original("columns", index):
            for key in COL_DIMENSIONS:
                attrs.pop(key, None)
            attrs.update(state["columns"].get(index, {}))
        else:
            attrs.pop("hidden", None)
        if not attrs:
            continue
        if last is not None and int(last.get("max")) == index - 1 and attrs == {
            k: v for k, v in last.attrib.items() if k not in ("min", "max")
        }:
            last.set("max", str(index))
        else:
            last = node("col", {"min": str(index), "max": str(index), **attrs})
            result.append(last)
    raw = set_element(raw, "cols", result if len(result) else None)
    return set_element(raw, "sheetFormatPr", state["format"]) if state.get("preserve_format", True) else raw


def structural_metadata(p, operations):
    """Chụp metadata trước engine và ánh xạ tuần tự, kể cả sheet vừa copy/rename."""
    from . import excel_threaded as threaded, excel_x14 as x14
    states = {name: {"threaded": threaded.capture(p, part),
                     "x14": x14.capture(p, part),
                     "validations": get_element(p.read(part), "dataValidations"),
                     "hyperlinks": hyperlink_metadata(p, part),
                     "comments": comment_metadata(p, part),
                     "charts": chart_metadata(p, part),
                     **dimension_metadata(p.read(part))}
              for name, part in p.sheets().items()}
    for state in states.values():
        if state["threaded"] is not None:
            state["comments"] = {}
    for op in operations:
        kind = op["op"]
        sheet = op.get("sheet")
        if kind == "copy_sheet":
            states[op["name"]] = copy.deepcopy(states[sheet])
            x14.remap_ids(states[op["name"]]["x14"])
            x14.map_payload(states[op["name"]]["x14"], sheet,
                            dict(op="rename_sheet", sheet=sheet, name=op["name"]))
            if states[op["name"]]["threaded"] is not None:
                threaded.remap_ids(states[op["name"]]["threaded"])
            for chart in states[op["name"]]["charts"]:
                for series in chart:
                    series["formulas"] = [map_validation_formula(f, sheet,
                        dict(op="rename_sheet", sheet=sheet, name=op["name"]))
                        for f in series["formulas"]]
            vals = states[op["name"]]["validations"]
            if vals is not None:
                for f in vals.iter():
                    if f.tag in (Q + "formula1", Q + "formula2") and f.text:
                        f.text = map_validation_formula(f.text, sheet,
                            dict(op="rename_sheet", sheet=sheet, name=op["name"]))
        elif kind == "add_sheet":
            # Không có metadata gốc: giữ nguyên giá trị của engine cho sheet mới.
            states[op["name"]] = dict(threaded=None, x14=None, validations=None, hyperlinks=[], comments={}, charts=[], rows={}, columns={},
                                     original_rows=[], original_columns=[], format=None,
                                     preserve_format=False)
        else:
            for name, state in states.items():
                x14.map_payload(state["x14"], name, op)
                for chart in state["charts"]:
                    if any(s["literal"] is not None for s in chart):
                        if not any(s["formulas"] for s in chart):
                            raise ValueError("Chart tên series chữ không có tham chiếu để nhận diện")
                        for series in chart:
                            series["formulas"] = [map_validation_formula(f, name, op)
                                                  for f in series["formulas"]]
                if name == sheet and kind.endswith(("rows", "columns")):
                    threaded.map_bundle(state["threaded"], op)
                    map_dimensions(state, op)
                    state["comments"] = {ref: value for old, value in state["comments"].items()
                        for ref in map_reference(old, op, overwrite=True)}
                    links = []
                    for link, target in state["hyperlinks"]:
                        for ref in map_reference(link.get("ref"), op, overwrite=True):
                            mapped = copy.deepcopy(link)
                            mapped.set("ref", ref)
                            links.append((mapped, target))
                    state["hyperlinks"] = links
                vals = state["validations"]
                if vals is None:
                    continue
                for val in list(vals):
                    if name == sheet and kind.endswith(("rows", "columns")):
                        refs = [r for ref in val.get("sqref").split()
                                for r in map_reference(ref, op, overwrite=True)]
                        if not refs:
                            vals.remove(val)
                            continue
                        val.set("sqref", " ".join(refs))
                    for f in val:
                        if f.tag in (Q + "formula1", Q + "formula2") and f.text:
                            f.text = map_validation_formula(f.text, name, op)
                vals.set("count", str(len(vals)))
            if kind == "rename_sheet":
                states[op["name"]] = states.pop(sheet)
            elif kind == "delete_sheet":
                del states[sheet]
    return states


def restore_structural_metadata(p, states):
    from .excel_threaded import restore_all
    from .excel_x14 import restore as restore_x14
    restore_all(p, states)
    for name, state in states.items():
        part = p.sheet(name)
        vals = state["validations"]
        raw = set_element(p.read(part), "dataValidations", vals if vals is not None and len(vals) else None)
        p.put(part, restore_dimensions(raw, state))
        restore_hyperlinks(p, part, state["hyperlinks"])
        restore_comment_authors(p, part, state["comments"])
        restore_chart_literals(p, part, state["charts"])
        restore_x14(p, part, state["x14"])


def builtin_names(p):
    return {n.get("name") for n in xml(p.read("xl/workbook.xml")).findall(
        f"{Q}definedNames/{Q}definedName") if n.get("name", "").startswith("Excel_BuiltIn_")}


def remove_added_builtin_names(p, original):
    root = xml(p.read("xl/workbook.xml"))
    names = root.find(Q + "definedNames")
    if names is not None:
        for name in list(names):
            value = name.get("name", "")
            if value.startswith("Excel_BuiltIn_") and value not in original:
                names.remove(name)
        p.put("xl/workbook.xml", dump(root))


def run_uno(source, output, operations=None):
    from . import excel_ref as ref_errors
    # Kiểm tra lại ngay trước engine; không để macro/link đi qua cả đường recalc.
    guarded = Package(source)
    epoch1904 = date1904(guarded)
    original_builtin_names = builtin_names(guarded)
    try:
        original_errors = error_metadata(guarded, operations or [])
        normalize_worksheets(guarded, structural=bool(operations))
        # Sau chuẩn hóa để prefix khai cục bộ không che nội dung ở biên sheet.
        ref_state = ref_errors.capture(guarded, operations or [])
        # Tính lại chỉ lấy cache từ output, nên link và kích thước ở file gốc không mất.
        metadata = structural_metadata(guarded, operations) if operations else None
        for part in list(guarded.sheets().values()) + ["xl/workbook.xml"]:
            formulas = (el.text or "" for el in iter_elements(guarded.read(part))
                        if el.tag in (Q + "f", Q + "definedName",
                                      "{http://schemas.microsoft.com/office/excel/2006/main}f"))
            if any(
                re.search(
                    r"(?i)(?:^|[^A-Z0-9_])(?:_xlfn\.)?(WEBSERVICE|DDE|RTD|CALL|REGISTER\.ID|SQL\.REQUEST|CUBEVALUE|CUBEMEMBER|STOCKHISTORY|IMAGE|IMPORTXML|IMPORTDATA|IMPORTHTML)\s*\(",
                    f,
                )
                or re.search(r"\[[^\]]+\][^!]*!", f)
                for f in formulas
            ):
                raise ValueError("Formula có truy cập dữ liệu ngoài không được phép chạy")
    except Exception:
        guarded.close()
        raise
    guarded.close()
    soffice, python = _runtime()
    with tempfile.TemporaryDirectory(prefix="office-uno-", dir=Path(output).parent) as temp:
        temp = Path(temp)
        prepared = Package(source)
        try:
            engine_source = Path(source)
            normalized = normalize_worksheets(prepared, structural=bool(operations))
            normalized = ref_errors.prepare(prepared) or normalized
            if operations:
                normalized = normalize_print_names(prepared) or normalized
            if normalized:
                engine_source = temp / "normalized.xlsx"
                prepared.save(engine_source)
        finally:
            prepared.close()
        request = temp / "request.json"
        request.write_text(
            json.dumps(
                {
                    "source": str(engine_source.resolve()),
                    "output": str(Path(output).resolve()),
                    "profile": str(temp / "profile"),
                    "soffice": soffice,
                    "operations": operations or [],
                }
            ),
            encoding="utf-8",
        )
        started = time.monotonic()
        try:
            r = subprocess.run(
                [python, str(Path(__file__).with_name("excel_uno.py")), str(request)],
                capture_output=True,
                text=True,
            )
        except OSError as e:
            raise ValueError("LibreOffice UNO không hoàn tất: " + str(e)) from e
        if r.returncode != 0:
            raise ValueError("LibreOffice UNO thất bại: " + (r.stderr.strip() or r.stdout.strip())[-3000:])
        try:
            receipt = json.loads(r.stdout)
        except json.JSONDecodeError as e:
            raise ValueError("UNO không trả receipt JSON") from e
        if not receipt.get("calculate_all") or not Path(output).is_file():
            raise ValueError("Không có kết quả calculateAll")
        calculated = Package(output)
        try:
            if date1904(calculated) != epoch1904:
                raise ValueError("UNO đổi hệ ngày 1900/1904; từ chối kết quả")
            # Đổi cấu trúc chỉ kiểm một lần, sau khi khôi phục metadata.
            if not operations:
                ref_errors.validate(calculated, ref_state, structural=False)
            receipt["preexisting_error_cells"] = validate_errors(calculated, original_errors)
            if operations:
                normalize_worksheets(calculated)
                restore_structural_metadata(calculated, metadata)
                remove_added_builtin_names(calculated, original_builtin_names)
                ref_errors.restore_names(calculated, ref_state)
                ref_errors.validate(calculated, ref_state, structural=True)
                repaired = temp / "repaired.xlsx"
                calculated.save(repaired)
        finally:
            calculated.close()
        if operations:
            shutil.copyfile(repaired, output)
        receipt["seconds"] = round(time.monotonic() - started, 6)
        return receipt


def _cache_rows(raw, caches, sheet, errors=None):
    """Cập nhật tại chỗ theo hàng, giữ nguyên thứ tự ô và các hàng không có công thức."""
    raw = normalize_worksheet(raw)
    namespaces = next(E.iterparse(io.BytesIO(raw), events=("start",),
                                 resolve_entities=False, no_network=True))[1].nsmap
    formula_tag, value_tag = Q + "f", Q + "v"
    count = 0

    def update(match):
        nonlocal count
        data = match[0]
        if b"<f" not in data:
            return data
        row = fragment(data, namespaces)
        for f in row.iter(formula_tag):
            c = f.getparent()
            if c.tag != Q + "c" or c.getparent() is not row:
                raise ValueError("Cấu trúc công thức không hỗ trợ")
            address = c.get("r")
            coord(address)
            if address not in caches:
                raise ValueError("UNO làm mất công thức: " + sheet + "!" + address)
            value, has_cache = caches.pop(address)
            if not has_cache or value is None:
                raise ValueError("Thiếu cached value: " + sheet + "!" + address)
            v = f.getnext()
            if v is None or v.tag != value_tag:
                old = c.find(value_tag)
                if old is not None:
                    c.remove(old)
                v = E.Element(value_tag)
                f.addnext(v)
            if c.get("t") == "inlineStr":
                inline = c.find(Q + "is")
                if inline is not None:
                    c.remove(inline)
            if (errors or {}).get(address) == value and isinstance(value, str):
                c.set("t", "e")
                v.text = value
            elif isinstance(value, bool):
                c.set("t", "b")
                v.text = "1" if value else "0"
            elif isinstance(value, str):
                c.set("t", "str")
                v.text = value
            else:
                c.attrib.pop("t", None)
                v.text = str(value)
            count += 1
        return frag_dump(row)

    result, rows = ROW.subn(update, raw)
    if rows != len(re.findall(rb"<row\b", raw)):
        raise ValueError("Worksheet có row thiếu r hoặc cấu trúc không hỗ trợ")
    # UNO có thể đổi literal boolean thành TRUE()/FALSE(). Chỉ dùng cache
    # tại địa chỉ công thức của nguồn, bỏ qua ô do bộ xuất tự tạo.
    return result, count


def transplant_caches(original, calculated, output):
    """Chuyển cached value, giữ nguyên công thức và mọi part ngoài vùng cache."""
    p = Package(original)
    q = Package(calculated)
    count = 0
    try:
        if date1904(p) != date1904(q):
            raise ValueError("Cache khác hệ ngày 1900/1904; từ chối ghép")
        baseline = error_metadata(p)
        error_count = validate_errors(q, baseline)
        for sheet, part in p.sheets().items():
            calculated_part = q.sheet(sheet)
            caches = {}
            for address, value, formula, typ, has_cache in scan_cells(q, calculated_part):
                if formula is not None:
                    if address in caches:
                        raise ValueError("Trùng địa chỉ công thức: " + sheet + "!" + address)
                    caches[address] = (value, has_cache)

            raw = p.read(part)
            if b"<f" in raw or b":f" in raw or caches:
                updated, changed = _cache_rows(raw, caches, sheet, baseline.get(sheet))
                if changed:
                    p.put(part, updated)
                    count += changed
        # Không cho Excel dùng calcChain cũ sau thay đổi công thức.
        if p.has("xl/calcChain.xml"):
            p.removed.add("xl/calcChain.xml")
            rels = xml(p.read("xl/_rels/workbook.xml.rels"))
            for rel in list(rels):
                if rel.get("Type") == REL + "/calcChain":
                    rels.remove(rel)
            p.put("xl/_rels/workbook.xml.rels", dump(rels))
            types = xml(p.read("[Content_Types].xml"))
            for x in list(types):
                if x.get("PartName") == "/xl/calcChain.xml":
                    types.remove(x)
            p.put("[Content_Types].xml", dump(types))
        p.save(output)
        return {"cached_formula_cells": count, "preexisting_error_cells": error_count, "fidelity": "cache-transplant"}
    finally:
        p.close()
        q.close()


def recalculate(source: Path, staged: Path) -> dict:
    started = time.monotonic()
    with tempfile.TemporaryDirectory(prefix="office-recalc-", dir=Path(staged).parent) as temp:
        calculated = Path(temp) / "calculated.xlsx"
        engine = run_uno(source, calculated)
        result = transplant_caches(source, calculated, staged)
    result.update(engine=engine, seconds=round(time.monotonic() - started, 6))
    return result


def validate_structural(op):
    kind = op["op"]
    if kind in {"insert_rows", "delete_rows", "insert_columns", "delete_columns"}:
        allowed(op, {"sheet", "index", "count"}, {"sheet", "index"})
        limit = 1048576 if kind.endswith("rows") else 16384
        if (
            type(op["index"]) is not int
            or type(op.get("count", 1)) is not int
            or not 1 <= op["index"] <= limit
            or not 1 <= op.get("count", 1) <= limit - op["index"] + 1
        ):
            raise ValueError("Index/count cấu trúc không hợp lệ")
    elif kind in {"move_rows", "move_columns"}:
        allowed(op, {"sheet", "start", "count", "destination"}, {"sheet", "start", "count", "destination"})
        limit = 1048576 if kind == "move_rows" else 16384
        a, n, b = op["start"], op["count"], op["destination"]
        if (
            any(type(x) is not int for x in [a, n, b])
            or not 1 <= a <= limit
            or not 1 <= n <= limit - a + 1
            or not 1 <= b <= limit - n + 1
            or (a < b + n and b < a + n)
        ):
            raise ValueError("Move start/count/destination không hợp lệ hoặc chồng lấn")
    elif kind == "add_sheet":
        allowed(op, {"name", "index"}, {"name"})
    elif kind == "copy_sheet":
        allowed(op, {"sheet", "name", "index"}, {"sheet", "name"})
    elif kind == "rename_sheet":
        allowed(op, {"sheet", "name"}, {"sheet", "name"})
    elif kind == "reorder_sheet":
        allowed(op, {"sheet", "index"}, {"sheet", "index"})
    elif kind == "delete_sheet":
        allowed(op, {"sheet"}, {"sheet"})
    if "name" in op:
        s = op["name"]
        if (
            not isinstance(s, str)
            or not s
            or len(s) > 31
            or re.search(r"[\[\]:*?/\\]", s)
            or s.startswith("'")
            or s.endswith("'")
        ):
            raise ValueError("Tên sheet không hợp lệ")
    if (
        "index" in op
        and kind in {"add_sheet", "copy_sheet", "reorder_sheet"}
        and (type(op["index"]) is not int or op["index"] < 1)
    ):
        raise ValueError("Sheet index phải >=1")


def edit(source: Path, staged: Path, spec: dict) -> dict:
    operations = spec.get("operations")
    if not isinstance(operations, list) or not operations:
        raise ValueError("Excel cần operations không rỗng")
    start = time.monotonic()
    phases = []
    data = False
    p = None
    current = Path(source)
    patch_seconds = 0
    with tempfile.TemporaryDirectory(prefix="office-excel-", dir=Path(staged).parent) as temp:
        temp = Path(temp)
        try:
            i = 0
            while i < len(operations):
                op = operations[i]
                if not isinstance(op, dict) or not isinstance(op.get("op"), str):
                    raise ValueError("Operation không hợp lệ")
                if op["op"] in STRUCTURAL:
                    group = []
                    while (
                        i < len(operations)
                        and isinstance(operations[i], dict)
                        and operations[i].get("op") in STRUCTURAL
                    ):
                        validate_structural(operations[i])
                        group.append(operations[i])
                        i += 1
                    if p is not None:
                        patch = temp / f"patch-{i}.xlsx"
                        t = time.monotonic()
                        p.save(patch)
                        patch_seconds += time.monotonic() - t
                        p.close()
                        p = None
                        current = patch
                    calculated = temp / f"structure-{i}.xlsx"
                    receipt = run_uno(current, calculated, group)
                    phases.append(
                        {"kind": "structural", "operations_applied": [x["op"] for x in group], **receipt}
                    )
                    current = calculated
                    data = False
                else:
                    if p is None:
                        p = Package(current)
                        normalize_worksheets(p)
                    t = time.monotonic()
                    data = local_operation(p, op) or data
                    patch_seconds += time.monotonic() - t
                    i += 1
            if p is not None:
                patch = temp / "patched.xlsx"
                t = time.monotonic()
                p.save(patch)
                patch_seconds += time.monotonic() - t
                p.close()
                p = None
                current = patch
            if data:
                receipt = recalculate(current, staged)
                phases.append({"kind": "recalculate", **receipt})
            else:
                shutil.copyfile(current, staged)
            # CLI gọi verify trước publish; direct caller cũng phải làm như vậy.
        except Exception:
            if Path(staged).exists():
                Path(staged).unlink()
            raise
        finally:
            if p is not None:
                p.close()
    return {
        "format": "xlsx",
        "operations": len(operations),
        "patch_seconds": round(patch_seconds, 6),
        "seconds": round(time.monotonic() - start, 6),
        "phases": phases,
        "recalculated": bool(phases),
    }


def error_metadata(p, operations=()):
    """Lỗi đã có, ánh xạ theo cùng thứ tự thao tác cấu trúc."""
    states = {name: {a: v for a, v, _, typ, _ in scan_cells(p, part) if typ == "e"}
              for name, part in p.sheets().items()}
    for op in operations:
        kind, sheet = op.get("op"), op.get("sheet")
        if kind == "copy_sheet":
            states[op["name"]] = dict(states[sheet])
        elif kind == "add_sheet":
            states[op["name"]] = {}
        elif kind == "rename_sheet":
            states[op["name"]] = states.pop(sheet)
        elif kind == "delete_sheet":
            states.pop(sheet)
        elif kind in STRUCTURAL and kind.endswith(("rows", "columns")):
            states[sheet] = {ref: value for old, value in states[sheet].items()
                             for ref in map_reference(old, op, overwrite=True)}
    return states


def existing_errors(source, operations=()):
    if source is None:
        return {}
    p = Package(source)
    try:
        return error_metadata(p, operations)
    finally:
        p.close()


def validate_errors(p, baseline):
    count = 0
    for sheet, part in p.sheets().items():
        for address, value, _, typ, _ in scan_cells(p, part):
            if typ == "e":
                if address not in baseline.get(sheet, {}) or baseline[sheet][address] != value:
                    raise ValueError("Workbook có lỗi mới hoặc đổi mã tại " + sheet + "!" + address + ": " + str(value))
                count += 1
    return count


def verify(source: Path | None, output: Path, spec: dict | None) -> dict:
    p = Package(output)
    formulas = 0
    error_count = 0
    baseline = existing_errors(source, (spec or {}).get("operations", []))
    checks = (spec or {}).get("checks", [])
    try:
        if not isinstance(checks, list):
            raise ValueError("checks phải là array")
        requested = {}
        for check in checks:
            allowed(
                check, {"sheet", "cell", "value", "formula", "style", "tolerance", "sheet_exists"}, {"sheet"}
            )
            if "sheet_exists" in check:
                if (check["sheet"] in p.sheets()) is not check["sheet_exists"]:
                    raise ValueError("Sheet existence check không khớp: " + check["sheet"])
            else:
                if "cell" not in check:
                    raise ValueError("Check cần cell")
                coord(check["cell"])
                p.sheet(check["sheet"])
                requested.setdefault(check["sheet"], set()).add(check["cell"])
        found = {}
        for sheet, part in p.sheets().items():
            for address, value, formula, typ, cache in scan_cells(p, part):
                if typ == "e":
                    if address not in baseline.get(sheet, {}) or baseline[sheet][address] != value:
                        raise ValueError("Workbook có lỗi mới hoặc đổi mã tại " + sheet + "!" + address + ": " + str(value))
                    error_count += 1
                if formula is not None:
                    formulas += 1
                    if not cache:
                        raise ValueError("Công thức thiếu cache tại " + sheet + "!" + address)
                if address in requested.get(sheet, set()):
                    found[(sheet, address)] = (value, formula)
        for check in checks:
            if "cell" not in check:
                continue
            value, formula = found.get((check["sheet"], check["cell"]), (None, None))
            if "value" in check:
                wanted = check["value"]
                tol = check.get("tolerance", 0)
                ok = (
                    abs(value - wanted) <= tol
                    if type(value) in (int, float) and type(wanted) in (int, float)
                    else type(value) == type(wanted) and value == wanted
                )
                if not ok:
                    raise ValueError(
                        "Value check không khớp tại "
                        + check["sheet"]
                        + "!"
                        + check["cell"]
                        + ": "
                        + repr(value)
                        + " != "
                        + repr(wanted)
                    )
            if "formula" in check and formula != check["formula"].lstrip("="):
                raise ValueError("Formula check không khớp tại " + check["sheet"] + "!" + check["cell"])
            if "style" in check:
                raw = p.read(p.sheet(check["sheet"]))
                m = re.search(
                    rb'<c\b[^>]*\br="' + check["cell"].encode() + rb'"[^>]*(?:/>|>.*?</c>)', raw, re.S
                )
                actual = fragment(m[0], worksheet_namespaces(raw)).get("s", "0") if m else "0"
                if int(actual) != check["style"]:
                    raise ValueError("Style check không khớp")
        return {"ok": True, "preexisting_error_cells": error_count, "formula_cells": formulas, "checks": len(checks), "sheets": len(p.sheets())}
    finally:
        p.close()


def _remove_rel(p, part, rid):
    relpath = posixpath.dirname(part) + "/_rels/" + posixpath.basename(part) + ".rels"
    root = xml(p.read(relpath))
    for rel in list(root):
        if rel.get("Id") == rid:
            root.remove(rel)
    p.put(relpath, dump(root))


def _drop_part(p, path):
    p.removed.add(path)
    p.changed.pop(path, None)
    types = xml(p.read("[Content_Types].xml"))
    for x in list(types):
        if x.get("PartName") == "/" + path:
            types.remove(x)
    p.put("[Content_Types].xml", dump(types))


def existing_object(p, part, raw, op):
    kind = op["op"]
    if kind in {"update_table", "remove_table"}:
        allowed(
            op, {"sheet", "name", "range", "style"} if kind == "update_table" else {"sheet", "name"}, {"name"}
        )
        relpath = posixpath.dirname(part) + "/_rels/" + posixpath.basename(part) + ".rels"
        tables = get_element(raw, "tableParts")
        if tables is None or not p.has(relpath):
            raise ValueError("Sheet không có table")
        rels = {x.get("Id"): x.get("Target") for x in xml(p.read(relpath))}
        found = None
        for t in tables:
            rid = t.get("{" + REL + "}id")
            path = posixpath.normpath(posixpath.dirname(part) + "/" + rels[rid])
            root = xml(p.read(path))
            if root.get("name") == op["name"]:
                found = (t, rid, path, root)
                break
        if found is None:
            raise ValueError("Không có table: " + str(op["name"]))
        t, rid, path, root = found
        if kind == "remove_table":
            pattern = re.compile(rb"(?i)(?<![A-Za-z0-9_])" + re.escape(op["name"].encode()) + rb"\s*\[")
            if any(
                pattern.search(p.read(sheetpart))
                for sheetpart in set(p.sheets().values())
                | {"xl/workbook.xml"}
                | {
                    name
                    for name in p.z.namelist() + list(p.changed)
                    if name.startswith(("xl/charts/", "xl/tables/"))
                    and name.endswith(".xml")
                    and name not in p.removed
                }
            ):
                raise ValueError("Table đang được structured reference sử dụng; từ chối xóa")
            tables.remove(t)
            tables.set("count", str(len(tables)))
            raw = set_element(raw, "tableParts", tables if len(tables) else None)
            _remove_rel(p, part, rid)
            _drop_part(p, path)
        else:
            if not {"range", "style"} & set(op):
                raise ValueError("update_table cần range hoặc style")
            if "range" in op:
                old = bounds(root.get("ref"))
                new = bounds(op["range"])
                if new[:3] != old[:3]:
                    raise ValueError(
                        "Chỉ thay hàng cuối table; giữ header và các cột để bảo toàn structured references"
                    )
                root.set("ref", op["range"])
                af = root.find(Q + "autoFilter")
                if af is not None:
                    af.set("ref", op["range"])
            if "style" in op:
                style = root.find(Q + "tableStyleInfo")
                if style is None:
                    style = node("tableStyleInfo")
                    root.append(style)
                style.set("name", str(op["style"]))
            p.put(path, dump(root))
        return raw, kind == "update_table" and "range" in op
    if kind == "remove_comment":
        allowed(op, {"sheet", "cell"}, {"cell"})
        coord(op["cell"])
        relpath = posixpath.dirname(part) + "/_rels/" + posixpath.basename(part) + ".rels"
        if not p.has(relpath):
            raise ValueError("Sheet không có comment")
        for rel in xml(p.read(relpath)):
            if rel.get("Type") != REL + "/comments":
                continue
            path = posixpath.normpath(posixpath.dirname(part) + "/" + rel.get("Target"))
            root = xml(p.read(path))
            comments = root.find(Q + "commentList")
            matches = [c for c in comments if c.get("ref") == op["cell"]]
            if not matches:
                raise ValueError("Ô không có comment")
            for c in matches:
                comments.remove(c)
            p.put(path, dump(root))
            return raw, False
        raise ValueError("Không có legacy comment; threaded comment chưa được hỗ trợ")
    allowed(
        op,
        {"sheet", "index", "path"}
        if kind == "replace_image"
        else {"sheet", "index", "title", "series", "legend"}
        if kind == "update_chart"
        else {"sheet", "index"},
        {"index"},
    )
    if type(op["index"]) is not int or op["index"] < 1:
        raise ValueError("Object index bắt đầu từ 1")
    drawing_node = get_element(raw, "drawing")
    if drawing_node is None:
        raise ValueError("Sheet không có drawing")
    relpath = posixpath.dirname(part) + "/_rels/" + posixpath.basename(part) + ".rels"
    target = next(
        x.get("Target") for x in xml(p.read(relpath)) if x.get("Id") == drawing_node.get("{" + REL + "}id")
    )
    dpath = posixpath.normpath(posixpath.dirname(part) + "/" + target)
    drawing = xml(p.read(dpath))
    dn = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    an = "http://schemas.openxmlformats.org/drawingml/2006/main"
    cn = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    image = kind in {"replace_image", "remove_image"}
    objects = (
        [anchor for anchor in drawing if anchor.find("{" + dn + "}pic") is not None]
        if image
        else [anchor for anchor in drawing if anchor.find(".//{" + cn + "}chart") is not None]
    )
    if op["index"] > len(objects):
        raise ValueError("Object index vượt số object")
    anchor = objects[op["index"] - 1]
    ref = anchor.find(".//{" + an + "}blip") if image else anchor.find(".//{" + cn + "}chart")
    rid = ref.get("{" + REL + "}embed" if image else "{" + REL + "}id")
    rels_path = posixpath.dirname(dpath) + "/_rels/" + posixpath.basename(dpath) + ".rels"
    target = next(x.get("Target") for x in xml(p.read(rels_path)) if x.get("Id") == rid)
    objpath = posixpath.normpath(posixpath.dirname(dpath) + "/" + target)
    if kind in {"remove_image", "remove_chart"}:
        drawing.remove(anchor)
        # Có thể nhiều anchor dùng cùng relationship; giữ target chung còn được dùng.
        if not any(
            v == rid
            for x in drawing.iter()
            for k, v in x.attrib.items()
            if k in ("{" + REL + "}id", "{" + REL + "}embed")
        ):
            _remove_rel(p, dpath, rid)
        p.put(dpath, dump(drawing))
        return raw, False
    if kind == "replace_image":
        if "path" not in op:
            raise ValueError("replace_image cần path")
        data, ext = image_payload(op["path"])
        path, n = next_part(p, "xl/media/image", "." + ext)
        p.put(path, data)
        content_type(p, path, "image/png" if ext == "png" else "image/jpeg")
        newrid = add_rel(p, dpath, "../media/" + posixpath.basename(path), "image")
        ref.set("{" + REL + "}embed", newrid)
        p.put(dpath, dump(drawing))
        return raw, False
    if not {"title", "series", "legend"} & set(op):
        raise ValueError("update_chart cần title, series hoặc legend")
    root = xml(p.read(objpath))
    chart = root.find("{" + cn + "}chart")
    if chart is None:
        raise ValueError("Chart OOXML không hỗ trợ")
    if "title" in op:
        old = chart.find("{" + cn + "}title")
        if old is not None:
            chart.remove(old)
        title = E.Element("{" + cn + "}title")
        tx = E.SubElement(title, "{" + cn + "}tx")
        rich = E.SubElement(tx, "{" + cn + "}rich")
        E.SubElement(rich, "{" + an + "}bodyPr")
        E.SubElement(rich, "{" + an + "}lstStyle")
        pp = E.SubElement(rich, "{" + an + "}p")
        rr = E.SubElement(pp, "{" + an + "}r")
        E.SubElement(rr, "{" + an + "}t").text = str(op["title"])
        chart.insert(0, title)
    if "series" in op:
        series = chart.findall(".//{" + cn + "}ser")
        if not isinstance(op["series"], list) or len(op["series"]) != len(series):
            raise ValueError("update_chart giữ nguyên số series")
        for ser, updates in zip(series, op["series"]):
            allowed(updates, {"name", "values", "categories"})
            if "name" in updates:
                tx = ser.find("{" + cn + "}tx")
                if tx is not None:
                    ser.remove(tx)
                tx = E.Element("{" + cn + "}tx")
                E.SubElement(tx, "{" + cn + "}v").text = str(updates["name"])
                ser.insert(2, tx)
            for key, tag, reftag in [("values", "val", "numRef"), ("categories", "cat", "strRef")]:
                if key not in updates:
                    continue
                el = ser.find("{" + cn + "}" + tag)
                if el is None:
                    raise ValueError("Chart không dùng val/cat; XY/bubble chưa hỗ trợ update series")
                el.clear()
                refel = E.SubElement(el, "{" + cn + "}" + reftag)
                E.SubElement(refel, "{" + cn + "}f").text = str(updates[key]).lstrip("=")
    if "legend" in op:
        legend = chart.find("{" + cn + "}legend")
        if legend is not None:
            chart.remove(legend)
        if op["legend"]:
            legend = E.Element("{" + cn + "}legend")
            E.SubElement(legend, "{" + cn + "}legendPos", {"val": "r"})
            plot = chart.find("{" + cn + "}plotArea")
            chart.insert(list(chart).index(plot) + 1, legend)
    p.put(objpath, dump(root))
    return raw, False
