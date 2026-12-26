#!/usr/bin/env python3
"""Đo sửa worksheet thường và có tiền tố trên dữ liệu số tự tạo, không cần mạng.

Chạy trên Linux có systemd user session:
  .venv/bin/python -P verification/bench_prefixed.py --output results.json
  Thêm --runs 3 --cells 100000,500000,1000000 --memory-mib 6144 nếu cần.
Mỗi lượt là tiến trình mới; thời gian gồm khởi động, đọc ZIP và ghi kết quả.
RAM là cgroup peak (trung vị các lượt), không phải RSS. Kiểm tra ngoài pha đo.
Normalizer ghi XML riêng, không đóng gói lại ZIP. Fixture và log tạm tự xóa.
Ca width đổi độ rộng cột, không gọi LibreOffice, nên thấy riêng phần của bộ công cụ.
Ca set ghi một ô rồi tính lại bằng LibreOffice, như một lần sửa thông thường.
"""
import argparse
import hashlib
import json
from pathlib import Path
import platform
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
OFFICE = [sys.executable, "-P", str(ROOT / "office.py")]
PART = "xl/worksheets/sheet1.xml"
VERSION = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))["version"]
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
Q = "{" + NS + "}"
TAG = re.compile(rb"<(/?)([A-Za-z_][\w.-]*)(?=[\s/>])")


def rewrite(source, target):
    """Chỉ dùng cho fixture một namespace do chính script này tạo; RAM theo chunk."""
    pending = b""
    while chunk := source.read(256 * 1024):
        pending += chunk
        end = pending.rfind(b">") + 1
        if end:
            complete, pending = pending[:end], pending[end:]
            complete = TAG.sub(rb"<\1x:\2", complete)
            complete = complete.replace(b'xmlns="' + NS.encode() + b'"',
                                        b'xmlns:x="' + NS.encode() + b'"')
            target.write(complete)
    target.write(pending)


def check_xml(source, count, *, edited=False, prefixed=None):
    """Kiểm từng tọa độ/giá trị và digest mà không giữ toàn cây XML."""
    from lxml import etree as E
    digest, seen, first = hashlib.sha256(), 0, True
    for event, el in E.iterparse(source, events=("start", "end"),
                                 resolve_entities=False, no_network=True):
        if event == "start":
            if first:
                if el.tag != Q + "worksheet":
                    raise ValueError("Sai phần worksheet")
                if prefixed is not None and (el.prefix == "x") != prefixed:
                    raise ValueError("Tiền tố worksheet không đúng")
                first = False
            if not isinstance(el.tag, str) or not el.tag.startswith(Q):
                raise ValueError("Fixture có namespace ngoài dự kiến")
            continue
        if el.tag == Q + "c":
            row, col = divmod(seen, 20)
            address = f"{chr(65 + col)}{row + 1}"
            expected = 999 if edited and seen == 0 else col + 1
            value = el.find(Q + "v")
            if (el.get("r") != address or el.get("t", "n") != "n"
                    or el.find(Q + "f") is not None or value is None
                    or float(value.text) != expected):
                raise ValueError(f"Sai ô {address}")
            digest.update(f"{address}:{expected}\n".encode())
            seen += 1
        if el.tag in (Q + "c", Q + "row"):
            el.clear()
            while el.getprevious() is not None:
                del el.getparent()[0]
    if first or seen != count:
        raise ValueError(f"Sai số ô: {seen}, cần {count}")
    return {"cells": seen, "A1": 999 if edited else 1, "sha256": digest.hexdigest()}


def check_book(path, count, **kwargs):
    with zipfile.ZipFile(path) as book, book.open(PART) as source:
        return check_xml(source, count, **kwargs)


def fixtures(folder, count):
    rows, remainder = divmod(count, 20)
    template = [{"col": col, "style": 0, "value": col} for col in range(1, 21)]
    sheet = {"name": "Data", "margins": [0.7, 0.7, 0.75, 0.75, 0.3, 0.3],
             "row_blocks": ([{"start_row": 1, "end_row": rows, "cells": template}] if rows else []),
             "cells": [{"row": rows + 1, **cell} for cell in template[:remainder]]}
    spec = folder / "create.json"
    spec.write_text(json.dumps({"schema_version": 2, "mode": "constant_memory",
                                "styles": [{}], "sheets": [sheet]}), encoding="utf-8")
    normal, prefixed = folder / "normal.xlsx", folder / "prefixed.xlsx"
    done = subprocess.run([*OFFICE, "create", "--format", "xlsx", "--input", str(spec),
                           "--output", str(normal)], capture_output=True, text=True, timeout=180)
    if done.returncode:
        raise RuntimeError(done.stderr or done.stdout)
    with zipfile.ZipFile(normal) as src, zipfile.ZipFile(prefixed, "w") as dst:
        for info in src.infolist():
            with src.open(info) as source, dst.open(info, "w") as target:
                if info.filename == PART:
                    rewrite(source, target)
                else:
                    shutil.copyfileobj(source, target, 256 * 1024)
    plain = check_book(normal, count, prefixed=False)
    other = check_book(prefixed, count, prefixed=True)
    if plain != other:
        raise ValueError("Hai fixture khác dữ liệu")
    return normal, prefixed, plain


def normalize(source, output):
    from editing.excel import normalize_worksheet
    with zipfile.ZipFile(source) as book:
        raw = book.read(PART)
    Path(output).write_bytes(normalize_worksheet(raw))


def measure_case(folder, label, command, output, count, xml_bytes, runs, memory_mib, normalizer=False, edited=False):
    from verification.measure import run
    samples, reasons, checks = [], [], []
    for index in range(runs):
        directory = folder / f"{label}-{index}"
        try:
            data = run(directory, command, memory_mib=memory_mib, timeout=180)
        except subprocess.TimeoutExpired:
            reasons.append("Vượt thời gian đo 180 giây")
            samples.append({"status": "limit", "seconds": None, "peak_mib": None})
            continue
        stderr = (directory / "stderr.log").read_text()
        stdout = (directory / "stdout.log").read_text()
        # Thiếu measurement của child là lỗi hạ tầng, không phải chạm trần RAM.
        if "returncode" not in data:
            if (data.get("launcher_returncode") in (124, 137, 143, -9, -15)
                    or re.search(r"oom-kill|result.*timeout|timed out", stderr, re.I)):
                reasons.append(stderr.strip() or "Cgroup dừng trước khi ghi measurement")
                samples.append({"status": "limit", "seconds": None, "peak_mib": None})
                output.unlink(missing_ok=True)
                continue
            raise RuntimeError(stderr.strip() or "Không có measurement từ systemd child")
        status, reason = "ok", None
        if not data["pass_memory"]:
            events = data.get("memory_events", {})
            diagnostic = stderr + stdout
            if (int(events.get("oom", 0)) or int(events.get("oom_kill", 0))
                    or data["returncode"] in (137, -9, 143, -15)
                    or re.search(r"MemoryError|memory limit|memory cap|Cannot allocate memory|bad_alloc|trần RAM",
                                 diagnostic, re.I)):
                status, reason = "limit", stderr.strip() or "Cgroup chạm trần bộ nhớ/thời gian"
            else:
                status, reason = "error", stderr.strip() or stdout.strip() or "Measurement không đạt"
        if status == "ok":
            if normalizer:
                with output.open("rb") as source:
                    checks.append(check_xml(source, count, prefixed=False))
            else:
                recalculated = json.loads(stdout)["metrics"]["recalculated"]
                if recalculated != edited:
                    raise ValueError("Ca đo gọi LibreOffice không đúng dự kiến")
                checks.append(check_book(output, count, edited=edited))
        if reason:
            # Không lưu đường dẫn máy người chạy vào JSON công khai.
            reasons.append(reason.replace(str(ROOT), "<repo>").replace(str(folder), "<temp>")[-2000:])
        samples.append({"status": status, "seconds": data["elapsed_seconds"],
                        "peak_mib": round(data["peak_cgroup_bytes"] / 2**20, 3)})
        output.unlink(missing_ok=True)
    ok = [s for s in samples if s["status"] == "ok"]
    seconds = [s["seconds"] for s in ok]
    peaks = [s["peak_mib"] for s in samples if s["peak_mib"] is not None]
    result = {"status": "error" if any(s["status"] == "error" for s in samples)
              else "limit" if reasons else "ok",
              "seconds": round(statistics.median(seconds), 6) if seconds else None,
              "min": min(seconds, default=None), "max": max(seconds, default=None),
              "peak_mib": round(statistics.median(peaks), 3) if peaks else None,
              "worksheet_xml_mib": round(xml_bytes / 2**20, 6), "runs": runs,
              "successful_runs": len(ok), "memory": "cgroup", "samples": samples,
              "checks": checks, "reasons": reasons}
    print(f"{label}: {result['status']}", file=sys.stderr, flush=True)
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--runs", type=int, default=3)
    parser.add_argument("--cells", default="100000,500000,1000000")
    parser.add_argument("--memory-mib", type=int, default=6144)
    parser.add_argument("--label", nargs=2, metavar=("EN", "VI"), default=[VERSION, VERSION],
                        help="Tên phiên bản trên biểu đồ, tiếng Anh và tiếng Việt")
    args = parser.parse_args()
    try:
        counts = [int(n) for n in args.cells.split(",")]
    except ValueError:
        parser.error("--cells cần danh sách số nguyên, phân cách bằng dấu phẩy")
    if (args.runs < 1 or not 64 <= args.memory_mib <= 999999 or not counts
            or any(n < 1 or n > 20 * 1048576 for n in counts) or len(set(counts)) != len(counts)):
        parser.error("Cần runs > 0, 64 <= memory-mib <= 999999, cells khác nhau trong giới hạn sheet")
    if args.output.exists():
        parser.error("Chọn output chưa tồn tại")
    import docx, openpyxl, pptx
    cpu = next((line.split(":", 1)[1].strip() for line in Path("/proc/cpuinfo").read_text().splitlines()
                if line.startswith("model name")), "unknown")
    report = {"label": dict(zip(("en", "vi"), args.label)), "system": {"cpu": cpu, "os": platform.system(), "python": platform.python_version(),
                         "openpyxl": openpyxl.__version__, "python_docx": docx.__version__,
                         "python_pptx": pptx.__version__},
              "memory": "cgroup", "memory_mib": args.memory_mib,
              "statistics": "seconds chỉ tính lượt thành công; peak_mib tính mọi lượt có measurement; samples giữ lượt chạm trần",
              "results": {}, "checks": {}}
    with tempfile.TemporaryDirectory(prefix="office-prefixed-") as temp:
        for count in counts:
            folder = Path(temp) / str(count)
            folder.mkdir()
            normal, prefixed, check = fixtures(folder, count)
            report["checks"][str(count)] = check
            print(f"{count}: fixture thường/có tiền tố khớp {check['cells']} ô", file=sys.stderr, flush=True)
            specs = {}
            for name, operation in (("width", {"op": "column_width", "columns": "A", "width": 20}),
                                    ("set", {"op": "set_cells", "cells": {"A1": 999}})):
                specs[name] = folder / (name + ".json")
                specs[name].write_text(json.dumps({"schema_version": 1, "operations": [
                    {**operation, "sheet": "Data"}]}), encoding="utf-8")
            for kind, source in (("width_normal", normal), ("width_prefixed", prefixed),
                                 ("set_normal", normal), ("set_prefixed", prefixed), ("normalize", prefixed)):
                output = folder / ("out.xml" if kind == "normalize" else "out.xlsx")
                if kind == "normalize":
                    command = [sys.executable, "-P", str(Path(__file__).resolve()),
                               "--normalize", str(source), str(output)]
                else:
                    # measure.run không truyền OFFICE_MEMORY_MAX; env nằm trong command của child.
                    command = ["env", f"OFFICE_MEMORY_MAX={args.memory_mib}M",
                               *OFFICE, "edit", "--input", str(source),
                               "--spec", str(specs[kind.split("_")[0]]), "--output", str(output)]
                with zipfile.ZipFile(source) as book:
                    xml_bytes = book.getinfo(PART).file_size
                label = f"{count}_{kind}"
                report["results"][label] = measure_case(folder, label, command, output, count,
                    xml_bytes, args.runs, args.memory_mib, normalizer=kind == "normalize",
                    edited=kind.startswith("set"))
            shutil.rmtree(folder)
    text = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    args.output.write_text(text, encoding="utf-8")
    print(text, end="")
    return int(any(r["status"] == "error" for r in report["results"].values()))


if __name__ == "__main__":
    if sys.argv[1:2] == ["--normalize"]:
        normalize(*sys.argv[2:])
    else:
        try:
            sys.exit(main())
        except (OSError, RuntimeError, ValueError, subprocess.TimeoutExpired) as error:
            print(str(error), file=sys.stderr)
            sys.exit(1)
