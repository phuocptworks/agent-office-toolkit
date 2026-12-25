"""Engine UNO trong tiến trình riêng; không dùng profile người dùng."""

import json
from pathlib import Path
import subprocess
import sys
import time
import uuid
import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.task import XInteractionHandler
import unohelper
from com.sun.star.document.MacroExecMode import NEVER_EXECUTE
from com.sun.star.document.UpdateDocMode import NO_UPDATE


class AbortInteraction(unohelper.Base, XInteractionHandler):
    def handle(self, request):
        for continuation in request.getContinuations():
            if hasattr(continuation, "select"):
                # Chỉ chọn abort, tuyệt đối không approve hộp thoại link/macro.
                if "XInteractionAbort" in str(continuation.getTypes()):
                    continuation.select()
                    return


def props(**items):
    values = []
    for k, v in items.items():
        p = PropertyValue()
        p.Name = k
        p.Value = v
        values.append(p)
    return tuple(values)


def apply(doc, op):
    kind = op["op"]
    sheets = doc.Sheets
    if "sheet" in op and not sheets.hasByName(op["sheet"]):
        raise ValueError("Không có sheet: " + op["sheet"])
    if kind in ("add_sheet", "copy_sheet", "rename_sheet") and op["name"].casefold() in [
        name.casefold() for name in sheets.ElementNames
    ]:
        raise ValueError("Tên sheet đã tồn tại")
    if kind == "add_sheet":
        index = op.get("index", sheets.Count + 1)
        if index > sheets.Count + 1:
            raise ValueError("Sheet index vượt số sheet")
        sheets.insertNewByName(op["name"], index - 1)
    elif kind == "copy_sheet":
        index = op.get("index", sheets.Count + 1)
        if index > sheets.Count + 1:
            raise ValueError("Sheet index vượt số sheet")
        sheets.copyByName(op["sheet"], op["name"], index - 1)
    elif kind == "rename_sheet":
        sheets.getByName(op["sheet"]).setName(op["name"])
    elif kind == "reorder_sheet":
        if op["index"] > sheets.Count:
            raise ValueError("Sheet index vượt số sheet")
        sheets.moveByName(op["sheet"], op["index"] - 1)
    elif kind == "delete_sheet":
        if sheets.Count == 1:
            raise ValueError("Không được xóa sheet cuối")
        sheets.removeByName(op["sheet"])
    elif kind.startswith(("insert_", "delete_")):
        sheet = sheets.getByName(op["sheet"])
        collection = sheet.Rows if kind.endswith("rows") else sheet.Columns
        method = collection.insertByIndex if kind.startswith("insert_") else collection.removeByIndex
        method(op["index"] - 1, op.get("count", 1))
    elif kind in ("move_rows", "move_columns"):
        sheet = sheets.getByName(op["sheet"])
        idx = list(sheets.ElementNames).index(op["sheet"])
        rows = kind == "move_rows"
        start = op["start"] - 1
        count = op["count"]
        dest = op["destination"] - 1
        # moveRange cập nhật công thức, gồm tham chiếu ở sheet khác; nội dung đích bị thay thế.
        from com.sun.star.table import CellAddress, CellRangeAddress

        target_range = sheet.getCellRangeByPosition(
            0 if rows else dest,
            dest if rows else 0,
            16383 if rows else dest + count - 1,
            dest + count - 1 if rows else 1048575,
        )
        # CellFlags: VALUE=1, DATETIME=2, STRING=4, FORMULA=16, ANNOTATION=8.
        if target_range.queryContentCells(31).getCount():
            raise ValueError("Move đích có dữ liệu; từ chối ghi đè")
        target = CellAddress(idx, 0 if rows else dest, dest if rows else 0)
        source = CellRangeAddress(
            idx,
            0 if rows else start,
            start if rows else 0,
            16383 if rows else start + count - 1,
            start + count - 1 if rows else 1048575,
        )
        sheet.moveRange(target, source)
    else:
        raise ValueError("UNO operation không hỗ trợ")


def main():
    req = json.loads(Path(sys.argv[1]).read_text())
    source = Path(req["source"])
    output = Path(req["output"])
    profile = Path(req["profile"])
    pipe = "office_" + uuid.uuid4().hex
    command = [
        req["soffice"],
        "-env:UserInstallation=" + profile.as_uri(),
        "--headless",
        "--nologo",
        "--nodefault",
        "--norestore",
        "--nofirststartwizard",
        f"--accept=pipe,name={pipe};urp;StarOffice.ServiceManager",
    ]
    process = subprocess.Popen(command, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    document = desktop = None
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        started = time.monotonic()
        while True:
            try:
                context = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
                break
            except Exception:
                if time.monotonic() - started > 20 or process.poll() is not None:
                    raise RuntimeError("Không kết nối được UNO")
                time.sleep(0.05)
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = desktop.loadComponentFromURL(
            source.as_uri(),
            "_blank",
            0,
            props(
                Hidden=True,
                ReadOnly=False,
                UpdateDocMode=NO_UPDATE,
                MacroExecutionMode=NEVER_EXECUTE,
                InteractionHandler=AbortInteraction(),
            ),
        )
        if document is None:
            raise RuntimeError("LibreOffice không mở workbook")
        document.enableAutomaticCalculation(False)
        for op in req["operations"]:
            apply(document, op)
        document.enableAutomaticCalculation(True)
        document.calculateAll()
        document.storeAsURL(output.as_uri(), props(FilterName="Calc MS Excel 2007 XML", Overwrite=True))
        document.close(True)
        document = None
        print(
            json.dumps(
                {"calculate_all": True, "operations": len(req["operations"]), "engine": "LibreOffice UNO"}
            ),
            flush=True,
        )
    finally:
        if document is not None:
            try:
                document.close(True)
            except Exception:
                pass
        if desktop is not None:
            try:
                desktop.terminate()
            except Exception:
                pass
        try:
            process.wait(timeout=8)
        except subprocess.TimeoutExpired:
            process.terminate()
            try:
                process.wait(timeout=3)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait(timeout=3)
    if not output.is_file() or not output.stat().st_size:
        raise RuntimeError("Không có workbook output")


if __name__ == "__main__":
    main()
