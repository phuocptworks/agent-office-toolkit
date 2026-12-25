"""Kiểm tra hợp đồng và tính toàn vẹn OOXML dùng chung cho Word/PowerPoint."""

from zipfile import ZipFile
import math
import posixpath
from lxml import etree


def keys(obj, allowed, required=()):
    if not isinstance(obj, dict):
        raise ValueError("Expected object")
    extra = set(obj) - set(allowed)
    missing = set(required) - set(obj)
    if extra or missing:
        raise ValueError(f"Invalid keys: unknown={sorted(extra)}, missing={sorted(missing)}")


def integer(value, minimum=1, maximum=None):
    if type(value) is not int or value < minimum or (maximum is not None and value > maximum):
        raise ValueError(f"Expected integer in {minimum}..{maximum}: {value!r}")
    return value


def number(value, minimum=0, maximum=100000):
    if type(value) not in (int, float) or not math.isfinite(value) or not minimum <= value <= maximum:
        raise ValueError(f"Expected finite number in {minimum}..{maximum}")
    return value


def boolean(value):
    if type(value) is not bool:
        raise ValueError("Expected boolean")
    return value


def string(value, nonempty=False):
    if not isinstance(value, str) or (nonempty and not value):
        raise ValueError("Expected nonempty string" if nonempty else "Expected string")
    try:
        etree.Element("t").text = value
    except (ValueError, UnicodeError) as exc:
        raise ValueError("Invalid XML text") from exc
    return value


def choice(value, options):
    if value not in options:
        raise ValueError(f"Expected one of {list(options)}: {value!r}")
    return options[value] if isinstance(options, dict) else value


def item(items, index):
    return items[integer(index, 1, len(items)) - 1]


def color(value):
    import re

    if not isinstance(value, str) or not re.fullmatch("[0-9A-Fa-f]{6}", value):
        raise ValueError("Expected six hexadecimal RGB digits")
    return value


def operations(spec):
    keys(spec, {"schema_version", "operations", "checks"}, {"schema_version", "operations"})
    if type(spec["schema_version"]) is not int or spec["schema_version"] != 1:
        raise ValueError("Unsupported schema_version")
    if not isinstance(spec["operations"], list) or not spec["operations"]:
        raise ValueError("operations must be nonempty")
    if not isinstance(spec.get("checks", []), list):
        raise ValueError("checks must be an array")
    return spec["operations"]


def archive_verify(path):
    """Không giải nén file; xác nhận các quan hệ nội bộ và XML đều hợp lệ."""
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        if len(names) != len(archive.infolist()):
            raise ValueError("Duplicate ZIP members")
        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        relations = 0
        ids_by_part = {}
        relns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        refs = etree.XPath("//@r:id | //@r:embed | //@r:link", namespaces={"r": relns}, smart_strings=False)
        for name in sorted(names, key=lambda part: not part.endswith(".rels")):
            if not name.endswith((".xml", ".rels")):
                continue
            data = archive.read(name)
            if b"<!DOCTYPE" in data.upper() or b"<!ENTITY" in data.upper():
                raise ValueError("DTD/entity declarations are unsupported")
            root = etree.fromstring(data, parser)
            if name.endswith(".rels"):
                base = posixpath.dirname(posixpath.dirname(name))
                ids = set()
                for rel in root:
                    rid = rel.get("Id")
                    if rid in ids:
                        raise ValueError(f"Duplicate relationship {name}:{rid}")
                    ids.add(rid)
                    if rel.get("TargetMode") == "External":
                        continue
                    target = rel.get("Target", "").split("#")[0]
                    resolved = (
                        posixpath.normpath(posixpath.join(base, target))
                        if not target.startswith("/")
                        else target[1:]
                    )
                    if resolved not in names:
                        raise ValueError(f"Dangling relationship: {name} -> {resolved}")
                    relations += 1
                ids_by_part[name] = ids
            elif name != "[Content_Types].xml":
                # Đọc các .rels trước để kiểm tra tham chiếu ngay khi parse XML.
                relname = posixpath.join(posixpath.dirname(name), "_rels", posixpath.basename(name) + ".rels")
                missing = set(refs(root)) - ids_by_part.get(relname, set())
                if missing:
                    raise ValueError(f"Dangling XML relationship reference in {name}: {missing}")
        return {"parts": len(names), "internal_relationships": relations}


def preserved_parts(source, output, prefixes):
    """So sánh XML canonical cho các part không được phép thay đổi."""
    if source is None:
        return 0
    with ZipFile(source) as old, ZipFile(output) as new:
        count = 0
        for name in old.namelist():
            if name.endswith("/") or not name.startswith(tuple(prefixes)) or name.endswith(".rels"):
                continue
            if name not in new.namelist():
                raise ValueError(f"Protected part removed: {name}")
            a, b = old.read(name), new.read(name)
            if name.endswith(".xml"):
                parser = etree.XMLParser(remove_blank_text=True, resolve_entities=False, no_network=True)
                a = etree.tostring(etree.fromstring(a, parser), method="c14n")
                b = etree.tostring(etree.fromstring(b, parser), method="c14n")
            if a != b:
                raise ValueError(f"Protected part changed: {name}")
            count += 1
        return count


def check_equal(actual, expected, label):
    if actual != expected:
        raise ValueError(f"Check failed for {label}: expected {expected!r}, got {actual!r}")


def package_state(doc):
    """Băm dạng serialize trước edit để nhận ra part thực sự bị sửa."""
    from hashlib import sha256
    result = {}
    package = doc.part.package
    parts = package.parts if hasattr(package, "parts") else list(package.iter_parts())
    for part in [package, *parts]:
        if hasattr(part, 'partname'):
            result[str(part.partname).lstrip('/')] = sha256(part.blob).digest()
            name = str(part.partname.rels_uri).lstrip('/')
        else:
            name = '_rels/.rels'
        rels = part.rels if hasattr(part, 'rels') else part._rels
        result[name] = sha256(rels.xml).digest()
    return result


def preserve_package(doc, source, staged, before):
    """Giữ nguyên payload ZIP ngoài các part đã đổi, kể cả orphan part."""
    import shutil
    import tempfile
    from zipfile import ZipFile
    # Thư viện chỉ cấp tên theo graph hiện hành; tránh cả tên orphan trong ZIP.
    with ZipFile(source) as old:
        old_names = set(old.namelist())
        occupied = old_names | set(package_state(doc))
        package = doc.part.package
        parts = package.parts if hasattr(package, 'parts') else list(package.iter_parts())
        for part in parts:
            name = str(part.partname).lstrip('/')
            if name in before or (name not in old_names and str(part.partname.rels_uri).lstrip('/') not in old_names):
                continue
            stem, suffix = posixpath.splitext(name)
            candidate, index = name, 0
            while candidate in occupied or str(type(part.partname)('/' + candidate).rels_uri).lstrip('/') in occupied:
                index += 1
                candidate = f'{stem}_edit{index}{suffix}'
            part.partname = type(part.partname)('/' + candidate)
            occupied.add(candidate)
            occupied.add(str(part.partname.rels_uri).lstrip('/'))
        # python-pptx cache tên target; làm mới sau khi đổi tên part.
        for part in [package, *parts]:
            rels = part.rels if hasattr(part, 'rels') else part._rels
            for rel in rels.values():
                if not rel.is_external:
                    rel.__dict__.pop('target_partname', None)
                    rel.__dict__.pop('target_ref', None)
    after = package_state(doc)
    changed = {name for name, digest in after.items() if before.get(name) != digest}
    doc.save(staged)
    with ZipFile(source) as old, ZipFile(staged) as new, tempfile.TemporaryFile() as temp:
        old_names, new_names = set(old.namelist()), set(new.namelist())
        # Chỉ thêm khai báo cần cho part mới; không chuẩn hóa khai báo cũ.
        content_types = etree.fromstring(old.read('[Content_Types].xml'))
        serialized_types = etree.fromstring(new.read('[Content_Types].xml'))

        def media_type(root, name):
            override = next((x.get('ContentType') for x in root if x.get('PartName') == '/' + name), None)
            return override or next((x.get('ContentType') for x in root
                                     if x.get('Extension') == name.rsplit('.', 1)[-1]), None)

        for name in sorted(new_names - old_names):
            if name.endswith('/'):
                continue
            expected = media_type(serialized_types, name)
            if expected and media_type(content_types, name) != expected:
                etree.SubElement(content_types, '{http://schemas.openxmlformats.org/package/2006/content-types}Override',
                                 PartName='/' + name, ContentType=expected)
        with ZipFile(temp, 'w') as output:
            for name in [*old.namelist(), *(n for n in new.namelist() if n not in old_names)]:
                archive = new if name in new_names and (name in changed or name not in old_names) else old
                info = archive.getinfo(name)
                if name == '[Content_Types].xml':
                    data = etree.tostring(content_types, xml_declaration=True, encoding='UTF-8', standalone=True)
                    # Giữ nguyên byte khi tập khai báo không đổi.
                    if etree.tostring(content_types) == etree.tostring(etree.fromstring(old.read(name))):
                        data = old.read(name)
                    output.writestr(info, data)
                else:
                    with archive.open(name) as src, output.open(info, 'w') as dst:
                        shutil.copyfileobj(src, dst)
        temp.seek(0)
        # Đóng reader ZIP trước khi thay nội dung staged (cần cho Windows).
        new.close()
        with staged.open('wb') as stream:
            shutil.copyfileobj(temp, stream)
