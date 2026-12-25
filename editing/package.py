"""Kiểm tra cấu trúc và tính năng OOXML trước khi xử lý bản sao."""

from pathlib import Path, PurePosixPath
import stat
import io
import zipfile
from xml.etree import ElementTree as ET

MAX_PART = 256 * 1024**2
MAX_TOTAL = 1024**3
MAX_ENTRIES = 20000


def inspect_package(source, _nested=False, _depth=0, _budget=None):
    if _depth > 3:
        raise ValueError("Nested OOXML depth exceeds limit")
    if _budget is None:
        _budget = [0]
    suffix = ".xlsx" if _nested else Path(source).suffix.lower()
    if suffix not in {".xlsx", ".docx", ".pptx"}:
        raise ValueError("Supported input extensions: .xlsx, .docx, .pptx")
    risks = set()
    features = set()
    inventory = {
        "paragraphs": 0,
        "tables": 0,
        "slides": 0,
        "images": 0,
        "charts": 0,
        "sheets": 0,
        "cells": 0,
        "formulas": 0,
    }
    try:
        with zipfile.ZipFile(source) as archive:
            entries = archive.infolist()
            if len(entries) > MAX_ENTRIES or sum(i.file_size for i in entries) > MAX_TOTAL:
                raise ValueError("Archive exceeds entry count or expanded size limit")
            _budget[0] += sum(i.file_size for i in entries)
            if _budget[0] > MAX_TOTAL:
                raise ValueError("Nested archives exceed expanded size limit")
            seen = set()
            for info in entries:
                name = info.filename
                path = PurePosixPath(name)
                if (
                    not name
                    or "\\" in name
                    or path.is_absolute()
                    or ".." in path.parts
                    or ":" in name
                    or name in seen
                    or "\x00" in name
                ):
                    raise ValueError("Unsafe or duplicate archive member")
                seen.add(name)
                if info.flag_bits & 1:
                    raise ValueError("Encrypted archive is unsupported")
                if stat.S_ISLNK(info.external_attr >> 16):
                    raise ValueError("Archive symlink is unsupported")
                if info.file_size > MAX_PART or (
                    info.file_size > 10 * 1024**2 and info.file_size > max(info.compress_size, 1) * 1000
                ):
                    raise ValueError("Archive member exceeds expanded size or compression ratio limit")
                if info.is_dir():
                    continue
                low = name.lower()
                if "/media/" in low:
                    inventory["images"] += 1
                if low.startswith("ppt/slides/slide") and low.endswith(".xml"):
                    inventory["slides"] += 1
                if "/charts/chart" in low and low.endswith(".xml"):
                    inventory["charts"] += 1
                for token, risk in [
                    ("vbaproject", "macros"),
                    ("macrosheets/", "macros"),
                    ("xl/model/", "data_model"),
                    ("_xmlsignatures", "digital_signature"),
                    ("activex", "active_x"),
                    ("externallinks/", "external_links"),
                    ("pivottable", "pivot_tables"),
                    ("pivotcache", "pivot_tables"),
                    ("querytable", "queries"),
                    ("connections.xml", "queries"),
                    ("slicer", "slicers"),
                    ("diagrams/", "smart_art"),
                    ("threadedcomments", "threaded_comments"),
                ]:
                    if token in low:
                        risks.add(risk)
                if "embeddings/" in low:
                    if low.endswith(".xlsx"):
                        nested = inspect_package(
                            io.BytesIO(archive.read(info)), _nested=True, _depth=_depth + 1, _budget=_budget
                        )
                        risks.update(nested["risks"])
                        features.add("embedded_chart_workbook")
                    else:
                        risks.add("embedded_objects")
                if low.startswith("customxml/"):
                    features.add("custom_xml")
                if low.endswith((".xml", ".rels")):
                    parser = ET.XMLPullParser(events=("start", "end"))
                    tail = b""
                    stack = []
                    field_instruction = ""
                    try:
                        with archive.open(info) as stream:
                            while True:
                                chunk = stream.read(65536)
                                if not chunk:
                                    break
                                scan = (tail + chunk).upper()
                                if b"<!DOCTYPE" in scan or b"<!ENTITY" in scan:
                                    raise ValueError("XML document types and entities are unsupported")
                                tail = chunk[-32:]
                                parser.feed(chunk)
                                for event, element in parser.read_events():
                                    if event == "start":
                                        stack.append(element)
                                        continue
                                    tag = element.tag.rsplit("}", 1)[-1]
                                    if (
                                        element.tag
                                        == "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p"
                                    ):
                                        inventory["paragraphs"] += 1
                                    if (
                                        element.tag
                                        == "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tbl"
                                    ):
                                        inventory["tables"] += 1
                                    if (
                                        element.tag
                                        == "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet"
                                    ):
                                        inventory["sheets"] += 1
                                    if (
                                        element.tag
                                        == "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c"
                                    ):
                                        inventory["cells"] += 1
                                    if (
                                        element.tag
                                        == "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}f"
                                    ):
                                        inventory["formulas"] += 1
                                    if tag == "Override" and any(
                                        t in element.get("ContentType", "").lower()
                                        for t in ["macroenabled", "vbaproject", "macrosheet"]
                                    ):
                                        risks.add("macros")
                                    if "datamashup" in element.tag.lower():
                                        risks.add("queries")
                                    if tag == "Relationship" and "digital-signature" in element.get(
                                        "Type", ""
                                    ):
                                        risks.add("digital_signature")
                                    if tag in {"timing", "transition", "anim", "animMotion", "animEffect"}:
                                        risks.add("animations")
                                    if tag in {"oleObject", "object"}:
                                        risks.add("embedded_objects")
                                    if tag in {"attachedTemplate", "altChunk"}:
                                        risks.add("external_content")
                                    if (
                                        tag == "Relationship"
                                        and element.get("TargetMode", "").lower() == "external"
                                    ):
                                        if not element.get("Type", "").endswith("/hyperlink"):
                                            risks.add("external_links")
                                    if tag in {
                                        "sheetProtection",
                                        "workbookProtection",
                                        "documentProtection",
                                        "modifyVerifier",
                                    }:
                                        attrs = {k.rsplit("}", 1)[-1]: v for k, v in element.attrib.items()}

                                        def enabled(value):
                                            # Giá trị lạ được coi là active để tránh hạ khóa bảo vệ.
                                            return str(value).lower() not in {"0", "false", "off"}

                                        if tag == "sheetProtection":
                                            active = enabled(attrs.get("sheet", "0"))
                                        elif tag == "workbookProtection":
                                            active = any(
                                                enabled(attrs.get(k, "0"))
                                                for k in (
                                                    "lockStructure",
                                                    "lockWindows",
                                                    "lockRevision",
                                                    "lockRevisions",
                                                )
                                            )
                                        elif tag == "documentProtection":
                                            active = enabled(attrs.get("enforcement", "0"))
                                        else:
                                            active = True
                                        if active:
                                            risks.add(
                                                "sheet_protection"
                                                if tag == "sheetProtection"
                                                else "document_protection"
                                            )
                                        else:
                                            features.add("inactive_" + tag)
                                    if tag == "f" and element.get("t") in {"array", "dataTable"}:
                                        risks.add("special_formulas")
                                    if tag in {"extLst", "AlternateContent"}:
                                        features.add(tag)
                                    if tag == "fldChar" and element.get(
                                        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldCharType"
                                    ) in {"begin", "end"}:
                                        field_instruction = ""
                                    if tag in {"instrText", "fldSimple"}:
                                        instruction = (element.text or "") + element.get(
                                            "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instr",
                                            "",
                                        )
                                        field_instruction = (field_instruction + instruction)[-4096:]
                                        if any(
                                            t in (instruction + " " + field_instruction).upper()
                                            for t in ["DDE", "INCLUDETEXT", "INCLUDEPICTURE", "LINK "]
                                        ):
                                            risks.add("external_fields")
                                    element.clear()
                                    stack.pop()
                                    if stack:
                                        stack[-1].remove(element)
                        parser.close()
                    except ET.ParseError as exc:
                        raise ValueError("Malformed OOXML part: " + name) from exc
            required = {
                "[Content_Types].xml",
                "_rels/.rels",
                {".xlsx": "xl/workbook.xml", ".docx": "word/document.xml", ".pptx": "ppt/presentation.xml"}[
                    suffix
                ],
            }
            if not required <= seen:
                raise ValueError("Input is not the expected OOXML package")
            bad = archive.testzip()
            if bad:
                raise ValueError("Archive CRC failure")
    except zipfile.BadZipFile as exc:
        raise ValueError("Input must be an unencrypted valid OOXML ZIP package") from exc
    return {
        "format": suffix[1:],
        "parts": len(entries),
        "expanded_bytes": sum(i.file_size for i in entries),
        "inventory": inventory,
        "features": sorted(features),
        "risks": sorted(risks),
        "safe_to_edit": not (risks - ({"threaded_comments"} if suffix == ".xlsx" else set())),
    }


# Chỉ khó giữ nguyên khi sửa; render không ghi lại file và không chạy mã hay gọi ra ngoài vì chúng.
VIEW_ONLY_RISKS = {"animations", "digital_signature", "pivot_tables", "slicers", "smart_art", "special_formulas",
                   "threaded_comments"}


def require_safe(source, render=False):
    result = inspect_package(source)
    refused = [x for x in result["risks"] if not (render and x in VIEW_ONLY_RISKS)
               and not (result["format"] == "xlsx" and x == "threaded_comments")]
    if not render and "threaded_comments" in result["risks"] and result["format"] == "xlsx":
        from .excel import Package
        from .excel_threaded import validate_package
        p = Package(source)
        try:
            validate_package(p)
        except (ValueError, KeyError) as e:
            raise ValueError("Unsafe editing refused: threaded_comments (" + str(e) + ")") from e
        finally:
            p.close()
    if refused:
        raise ValueError(f"Unsafe {'rendering' if render else 'editing'} refused: " + ", ".join(refused))
    return result
