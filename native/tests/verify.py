"""Verify release artifacts using openpyxl, python-docx and stdlib ZIP/XML."""

import argparse
import json
import struct
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zlib
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.enum.section import WD_ORIENT
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
X = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"


def xml_parts(path):
    with ZipFile(path) as package:
        assert package.testzip() is None, path
        members = package.namelist()
        assert len(set(members)) == len(members)
        return {
            name: ET.fromstring(package.read(name))
            for name in members
            if name.endswith((".xml", ".rels"))
        }


def verify_normal(parts):
    styles = parts["word/styles.xml"]
    defaults = [s.get(W + "styleId") for s in styles.findall(W + "style")
                if s.get(W + "type") == "paragraph" and s.get(W + "default") == "1"]
    assert defaults == ["Normal"], defaults


def verify_xlsx(budget, readings):
    parts = xml_parts(budget)
    assert parts["xl/tables/table1.xml"].get("ref") == "A3:C5"
    chart = parts["xl/charts/chart1.xml"]
    assert "'Ngân sách'!$B$4:$B$5" in [node.text for node in chart.iter(C + "f")]
    assert [node.text for node in chart.find(".//" + C + "numCache").iter(C + "v")] == ["1200.5", "750"]
    book = load_workbook(budget)
    assert book.sheetnames == ["Ngân sách", "Ghi chú"]
    sheet = book["Ngân sách"]
    assert str(sheet.merged_cells) == "A1:C1"
    assert sheet["A1"].value == "Ngân sách quý IV"
    assert sheet["A1"].font.color.rgb == "FFFFFFFF"
    assert sheet["A1"].font.bold and sheet["A1"].font.sz == 15
    assert sheet["A1"].fill.fgColor.rgb == "FF17365D"
    assert sheet["A1"].border.top.style == "thin"
    assert sheet["A1"].alignment.horizontal == sheet["A1"].alignment.vertical == "center"
    assert sheet["A1"].alignment.wrap_text
    assert sheet.freeze_panes == "B4" and sheet.row_dimensions[1].height == 27
    assert 26 <= sheet.column_dimensions["A"].width < 27
    assert [sheet.cell(3, col).value for col in (1, 2, 3)] == ["Hạng mục", "Chi phí", "Duyệt"]
    assert sheet["B4"].number_format == "#,##0.00" and sheet["B4"].value == 1200.5
    assert sheet["C4"].value is True and sheet["C5"].value is False
    assert sheet["B7"].value == "=SUM(B4:B5)"
    assert load_workbook(budget, data_only=True)["Ngân sách"]["B7"].value == 1950.5
    assert book["Ghi chú"]["A1"].data_type == "s"
    assert book["Ghi chú"]["A1"].value == "=lưu dưới dạng văn bản"
    assert book["Ghi chú"]["D6"].value == "Dữ liệu mẫu"

    parts = xml_parts(readings)
    sheet_xml = parts["xl/worksheets/sheet1.xml"]
    assert sheet_xml.find(f".//{X}c[@r='C2']").get("t") == "inlineStr"
    assert "xl/sharedStrings.xml" not in parts
    stream = load_workbook(readings)["測定"]
    assert stream.auto_filter.ref == "C2:E9" and stream.freeze_panes == "A3"
    # rust_xlsxwriter rounds heights to whole pixels: 19 pt becomes 18.75 pt.
    assert stream.row_dimensions[13].height == 18.75
    assert stream["C3"].value == "Δ-x" and stream["D3"].value == 0.125
    assert stream["D9"].value is None and stream["D9"].number_format == "0.000"
    cached = load_workbook(readings, data_only=True)["測定"]
    assert cached["E3"].value is True and cached["E9"].value == "Có"
    assert cached["A11"].value == "#DIV/0!" and cached["A11"].data_type == "e"


def verify_docx(brief, notes):
    parts = xml_parts(brief)
    verify_normal(parts)
    section = parts["word/document.xml"].find(".//" + W + "sectPr")
    assert section.find(W + "pgMar").get(W + "left") == "1440"
    outline = parts["word/styles.xml"].find(f".//{W}style[@{W}styleId='Heading2']/{W}pPr/{W}outlineLvl")
    assert outline.get(W + "val") == "1"
    doc = Document(brief)
    assert doc.paragraphs[0].style.name == "Heading 1"
    assert str(doc.paragraphs[0].runs[0].font.color.rgb) == "17365D"
    normal = doc.paragraphs[1]
    assert normal.style.name == "Normal"
    assert normal.text == "Mục tiêu: đối chiếu dữ liệu & nghiệm thu\nGiai đoạn 1\tTháng 12"
    assert normal.runs[0].bold is True
    assert normal.runs[1].italic is True and normal.runs[1].font.size.pt == 12
    assert normal.runs[1].font.name == "Arial"
    table = doc.tables[0]
    assert not table.autofit
    assert [col.width.twips for col in table.columns] == [3000, 5800]
    assert table.cell(1, 1).text == "Bảng đối chiếu\nBiên bản bàn giao"
    assert table.cell(0, 0).width.twips == 3000
    shade = parts["word/document.xml"].find(".//" + W + "tcPr/" + W + "shd")
    assert shade.get(W + "fill") == "17365D"
    assert doc.paragraphs[2].paragraph_format.page_break_before
    assert doc.paragraphs[2].runs[0].bold is False
    assert doc.sections[0].header.paragraphs[0].text == "VĂN PHÒNG · 2026"
    assert doc.sections[0].footer.paragraphs[0].text == "Tài liệu mẫu"

    parts = xml_parts(notes)
    verify_normal(parts)
    assert any(element.get(W + "type") == "page"
               for element in parts["word/document.xml"].iter(W + "br"))
    doc = Document(notes)
    assert doc.sections[0].orientation == WD_ORIENT.LANDSCAPE
    assert doc.sections[0].page_width.twips == 15840
    assert doc.sections[0].right_margin.twips == 1200
    assert doc.paragraphs[0].text == "採集ノート"
    assert doc.paragraphs[-1].text == "Phụ lục" and doc.paragraphs[-1].style.name == "Heading 3"


def png_at(path):
    def chunk(kind, data):
        payload = kind + data
        return struct.pack("!I", len(data)) + payload + struct.pack("!I", zlib.crc32(payload))

    path.write_bytes(
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack("!IIBBBBB", 2, 1, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(b"\x00\xff\x00\x00\x00\xff\x00"))
        + chunk(b"IEND", b"")
    )


class Run:
    def __init__(self, binary, folder):
        self.binary = binary
        self.folder = folder
        self.failures_checked = 0

    def spec(self, name, spec):
        path = self.folder / f"{name}.json"
        path.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
        return path

    def invoke(self, kind, spec, output):
        return subprocess.run(
            [self.binary, kind, spec, output], capture_output=True, text=True, check=False
        )

    def successful(self, kind, spec, name):
        output = self.folder / name
        process = self.invoke(kind, spec, output)
        assert process.returncode == 0 and not process.stderr, process
        receipt = json.loads(process.stdout)
        assert len(process.stdout.splitlines()) == 1
        assert set(receipt) == {"backend", "output", "elapsed_ms"}
        assert receipt["output"] == str(output)
        assert isinstance(receipt["elapsed_ms"], int) and receipt["elapsed_ms"] >= 0
        assert receipt["backend"] == {"xlsx": "rust_xlsxwriter", "docx": "docx-rs"}[kind]
        assert output.is_file()
        return output

    def rejected(self, kind, spec, diagnostic, output=None):
        if isinstance(spec, dict):
            spec = self.spec("invalid", spec)
        if output is None:
            output = self.folder / f"rejected.{kind}"
        previously_exists = output.exists() or output.is_symlink()
        process = self.invoke(kind, spec, output)
        assert process.returncode != 0 and not process.stdout, process
        assert diagnostic in process.stderr and "panicked" not in process.stderr, process
        if not previously_exists:
            assert not output.exists()
        assert not list(self.folder.glob(".office-native-*")), list(self.folder.iterdir())
        self.failures_checked += 1


def verify_images(run):
    image = run.folder / "marker.png"
    png_at(image)
    picture = {"path": str(image), "width_px": 40, "height_px": 24}
    workbook = {"schema_version": 1, "sheets": [
        {"name": "Ảnh", "images": [{"anchor": {"row": 2, "col": 2}, "picture": picture}]}
    ]}
    document = {"schema_version": 1, "body": [{"type": "image", "picture": picture}]}
    xlsx = run.successful("xlsx", run.spec("image-xlsx", workbook), "image.xlsx")
    docx = run.successful("docx", run.spec("image-docx", document), "image.docx")
    xparts = xml_parts(xlsx)
    for part, prefix in ((xlsx, "xl"), (docx, "word")):
        with ZipFile(part) as package:
            media = [name for name in package.namelist() if name.startswith(prefix + "/media/") and not name.endswith("/")]
            assert len(media) == 1 and package.read(media[0]).startswith(b"\x89PNG\r\n\x1a\n")
    drawing = xparts["xl/drawings/drawing1.xml"]
    origin = drawing.find(".//{*}from")
    assert origin.find("{*}row").text == origin.find("{*}col").text == "2"
    doc = Document(docx)
    assert len(doc.inline_shapes) == 1
    assert (doc.inline_shapes[0].width, doc.inline_shapes[0].height) == (40 * 9525, 24 * 9525)
    assert xml_parts(docx)["word/document.xml"].find(".//" + WP + "extent") is not None

    picture["height_px"] = 4096
    run.rejected("docx", document, "image does not fit inside the page body")
    picture["height_px"] = 24
    image.write_bytes(b"\x89PNG\r\n\x1a\n")
    run.rejected("xlsx", workbook, "image must be a PNG")
    run.rejected("docx", document, "image must be a PNG")
    picture["path"] = "marker.png"
    run.rejected("docx", document, "image path must be absolute")


def verify_failures(run, existing, source):
    workbook = {"schema_version": 1, "sheets": [{"name": "Sheet"}]}
    sheet = workbook["sheets"][0]
    book = lambda **kwargs: {**workbook, "sheets": [{**sheet, **kwargs}]}
    cell = lambda row, col, val: {"at": {"row": row, "col": col}, "value": val}
    literal = {"type": "text", "text": "test"}
    first = cell(0, 0, literal)
    second = cell(1, 0, literal)
    area = {"first": {"row": 0, "col": 0}, "last": {"row": 1, "col": 1}}
    merge = {"range": area, "text": "title"}
    run.rejected("xlsx", {**workbook, "schema_version": 2}, "unsupported schema_version")
    run.rejected("xlsx", book(pivot_tables=[]), "unknown field")
    run.rejected("xlsx", book(cells=[second, first]), "nondecreasing row order")
    run.rejected("xlsx", book(cells=[first, first]), "duplicate cell")
    run.rejected("xlsx", book(cells=[cell(1048576, 0, literal)]), "outside Excel bounds")
    run.rejected("xlsx", book(cells=[{**first, "format": "missing"}]), "unknown format")
    run.rejected("xlsx", book(cells=[cell(0, 0, {"type": "blank", "payload": 4})]), "unknown field")
    run.rejected("xlsx", book(cells=[cell(0, 0, {"type": "text", "text": ""})]), "must not be empty")
    formula = {"type": "formula", "formula": "=1", "cached": {"type": "text", "text": "100"}}
    run.rejected("xlsx", book(cells=[cell(0, 0, formula)]), "another Excel type")
    run.rejected("xlsx", book(merges=[merge]), 'require mode "normal"')
    run.rejected("xlsx", book(tables=[area]), 'require mode "normal"')
    run.rejected("xlsx", book(charts=[{"anchor": {"row": 1, "col": 3}, "chart_type": "line",
                                     "series": []}]), 'require mode "normal"')
    run.rejected("xlsx", book(mode="normal", merges=[merge], cells=[first]), "overlaps a merge")
    run.rejected("xlsx", book(mode="normal", tables=[area], cells=[first]), "explicit text cell")
    run.rejected("xlsx", book(mode="normal", tables=[area], cells=[first, cell(0, 1, literal)]),
                 "duplicate table header")
    chart = {"anchor": {"row": 1, "col": 3}, "chart_type": "line", "series": [{
        "values": {"first": {"row": 0, "col": 0}, "last": {"row": 1, "col": 0}}
    }]}
    run.rejected("xlsx", book(mode="normal", charts=[chart], cells=[first, second]),
                 "chart values must reference literal numeric cells")
    chart["title"] = "Sheet!$A$1"
    run.rejected("xlsx", book(mode="normal", charts=[chart]), "chart label must be literal text")
    run.rejected("xlsx", {**workbook, "sheets": [sheet, {"name": "sHeeT"}]}, "duplicate sheet name")
    run.rejected("xlsx", book(name="History"), "reserved Excel sheet name")
    run.rejected("xlsx", {**workbook, "formats": [{"name": "bad", "font": {"size_pt": 0}}]},
                 "font size must be")

    paragraph = {"runs": [{"text": "Text"}]}
    word = lambda *blocks: {"schema_version": 1, "body": list(blocks)}
    p = lambda **fields: {"type": "paragraph", "paragraph": {**paragraph, **fields}}
    run.rejected("docx", word({"type": "section"}), "unknown variant")
    run.rejected("docx", word({"type": "page_break", "height": 22}), "unknown field")
    run.rejected("docx", word(p(heading=10)), "heading level")
    run.rejected("docx", word(p(runs=[{"text": "x", "underline": True}])), "unknown field")
    run.rejected("docx", word(p(runs=[{"text": "bad\x00"}])), "prohibited by XML")
    run.rejected("docx", word({"type": "table", "table": {
        "column_widths_twips": [140, 150], "rows": [[{"paragraphs": [paragraph]}]]
    }}), "expected 2")
    run.rejected("docx", word({"type": "table", "table": {
        "column_widths_twips": [20000], "rows": [[{"paragraphs": [paragraph]}]]
    }}), "wider than the page body")
    run.rejected("docx", {**word(p()), "header": [{"runs": [], "page_break_before": True}]},
                 "only on body paragraphs")
    run.rejected("docx", {**word(p()), "page": {
        "width_twips": 150, "height_twips": 150
    }}, "leave no body area")

    invalid = run.folder / "malformed.json"
    invalid.write_text('{"schema_version": 1,}', encoding="utf-8")
    run.rejected("xlsx", invalid, "invalid XLSX JSON")
    run.rejected("xlsx", Path("examples/budget.xlsx.json"), "must be absolute")
    run.rejected("xlsx", source, "create temporary output", run.folder / "absent" / "test.xlsx")

    original = existing.read_bytes()
    run.rejected("xlsx", source, "output already exists", existing)
    assert existing.read_bytes() == original
    link = run.folder / "link.xlsx"
    link.symlink_to(run.folder / "no-target.xlsx")
    run.rejected("xlsx", source, "output already exists", link)
    assert link.is_symlink() and not link.exists()


def verify_race(run, input_path):
    output = run.folder / "race.xlsx"
    args = [run.binary, "xlsx", input_path, output]
    processes = [subprocess.Popen(args, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
                 for _ in range(2)]
    results = [(*process.communicate(), process.returncode) for process in processes]
    assert sorted(result[2] for result in results) == [0, 1], results
    stdout, stderr, _ = next(result for result in results if result[2] == 0)
    assert not stderr and json.loads(stdout)["output"] == str(output)
    stdout, stderr, _ = next(result for result in results if result[2] != 0)
    assert not stdout and ("already exists" in stderr or "without overwrite" in stderr)
    assert not list(run.folder.glob(".office-native-*"))
    xml_parts(output)


def verify_sdk(binary, directory):
    subprocess.run([binary, directory], check=True)
    sheet_book = load_workbook(directory / "sdk.xlsx")
    assert sheet_book.defined_names["StockCount"].attr_text == "Inventory!$A$2"
    assert sheet_book["Inventory"]["A2"].value == 42
    verify_normal(xml_parts(directory / "sdk.docx"))
    paragraph = Document(directory / "sdk.docx").paragraphs[0]
    assert paragraph.style.name == "Normal" and paragraph.paragraph_format.left_indent.twips == 480


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--binary", type=Path, default=ROOT / "target/release/office-native")
    parser.add_argument("--sdk", type=Path, default=ROOT / "target/release/examples/sdk")
    abi = parser.parse_args()
    with tempfile.TemporaryDirectory(prefix="office-native-test-", dir=ROOT / "target") as folder:
        run = Run(abi.binary.resolve(), Path(folder))
        examples = ROOT / "examples"
        budget_source = examples / "budget.xlsx.json"
        budget = run.successful("xlsx", budget_source, "budget.xlsx")
        readings = run.successful("xlsx", examples / "measurements.xlsx.json", "measurements.xlsx")
        verify_xlsx(budget, readings)
        print("PASS 2 XLSX layouts (ZIP/XML + openpyxl), including formula caches, table and chart")
        brief = run.successful("docx", examples / "brief.docx.json", "brief.docx")
        notes = run.successful("docx", examples / "field-notes.docx.json", "field-notes.docx")
        verify_docx(brief, notes)
        print("PASS 2 DOCX layouts (ZIP/XML + python-docx), including default Normal")
        verify_images(run)
        print("PASS PNG packages for XLSX and DOCX")
        verify_failures(run, budget, budget_source)
        print(f"PASS {run.failures_checked} negative cases")
        verify_race(run, budget_source)
        print("PASS concurrent publish without overwrite")
        verify_sdk(abi.sdk.resolve(), Path(folder))
        print("PASS SDK re-exports and native APIs beyond JSON v1")


if __name__ == "__main__":
    main()
