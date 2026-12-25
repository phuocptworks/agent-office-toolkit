"""So sánh fixture tạo mới và bản sao tài liệu thực; chỉ ghi số đo tổng hợp."""

import argparse
from concurrent.futures import ThreadPoolExecutor
import json
import math
from pathlib import Path
import shutil
import statistics
import subprocess
import sys
import tempfile
import time
import zipfile
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from verification.bench_edit import measured, summarize, disk_bytes
from editing.core import fingerprint, module
from editing.package import require_safe


def first_text(path):
    part = "word/document.xml" if path.suffix == ".docx" else "ppt/slides/slide1.xml"
    ns = (
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        if path.suffix == ".docx"
        else "http://schemas.openxmlformats.org/drawingml/2006/main"
    )
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read(part))
        return next(
            node.text for node in root.iter("{" + ns + "}t") if node.text and len(node.text.strip()) >= 3
        )


def counts(path):
    with zipfile.ZipFile(path) as archive:
        result = {
            "bytes": path.stat().st_size,
            "parts": len(archive.infolist()),
            "expanded_bytes": sum(i.file_size for i in archive.infolist()),
        }
        result["tables"] = result["paragraphs"] = result["slides"] = result["images"] = result["charts"] = 0
        for info in archive.infolist():
            if "/media/" in info.filename and not info.is_dir():
                result["images"] += 1
            if "/charts/chart" in info.filename and info.filename.endswith(".xml"):
                result["charts"] += 1
            if info.filename.startswith("ppt/slides/slide") and info.filename.endswith(".xml"):
                result["slides"] += 1
            if info.filename == "word/document.xml":
                root = ET.fromstring(archive.read(info))
                result["tables"] = sum(1 for n in root.iter() if n.tag.endswith("}tbl"))
                result["paragraphs"] = sum(1 for n in root.iter() if n.tag.endswith("}p"))
        return result


def measured_disk(directory, command, timeout, temporary):
    peak = 0
    with ThreadPoolExecutor(max_workers=1) as executor:
        future = executor.submit(measured, directory, command, timeout)
        while not future.done():
            try:
                peak = max(peak, disk_bytes(temporary))
            except FileNotFoundError:
                pass
            time.sleep(0.01)
        result = future.result()
    result["observed_temp_disk_peak_bytes"] = max(peak, disk_bytes(temporary))
    return result


def run_case(label, original, workspace, python, timeout):
    original = Path(original).resolve()
    digest = fingerprint(original)
    source = workspace / (label + original.suffix)
    shutil.copyfile(original, source)
    source.chmod(0o400)
    require_safe(source)
    text = first_text(source)
    spec = workspace / (label + ".json")
    spec.write_text(
        json.dumps(
            {
                "schema_version": 1,
                "operations": [{"op": "replace_text", "find": text, "replace": text + " [BENCH]"}],
                "checks": [{"kind": "contains_text", "text": text + " [BENCH]"}],
            },
            ensure_ascii=False,
        )
    )
    result = {
        "label": label,
        "format": source.suffix[1:],
        "inventory": counts(source),
        "spec_bytes": spec.stat().st_size,
        "token_approximation": math.ceil(spec.stat().st_size / 4),
        "phases": {},
    }
    for backend in ["toolkit", "library"]:
        runs = []
        for index in range(5):
            if index == 3:
                times = [r["elapsed_seconds"] for r in runs]
                if (max(times) - min(times)) / statistics.median(times) <= 0.1:
                    break
            run_dir = workspace / (label + "-" + backend + "-" + str(index))
            run_dir.mkdir()
            output = run_dir / ("output" + source.suffix)
            command = (
                [
                    python,
                    "-P",
                    str(ROOT / "office.py"),
                    "edit",
                    "--input",
                    str(source),
                    "--spec",
                    str(spec),
                    "--output",
                    str(output),
                    "--timeout",
                    str(timeout),
                ]
                if backend == "toolkit"
                else [
                    python,
                    "-P",
                    str(ROOT / "verification/bench_edit.py"),
                    "--baseline",
                    "--input",
                    str(source),
                    "--spec",
                    str(spec),
                    "--output",
                    str(output),
                ]
            )
            command = ["/usr/bin/env", "TMPDIR=" + str(run_dir), *command]
            measurement = measured_disk(run_dir / "measurement", command, timeout + 10, run_dir)
            if not measurement.get("pass_memory"):
                raise ValueError(
                    "Measurement failed "
                    + label
                    + " "
                    + backend
                    + ": "
                    + (run_dir / "measurement/stderr.log").read_text()
                )
            # Xác minh sau phép đo baseline; phase toolkit đã gồm verify trong CLI.
            verification = module(source).verify(source, output, json.loads(spec.read_text()))
            if verification.get("ok") is False or verification.get("passed") is False:
                raise ValueError("Baseline verification failed")
            measurement["output_bytes"] = output.stat().st_size
            measurement["minimum_logical_write_bytes"] = output.stat().st_size + (
                source.stat().st_size if backend == "toolkit" else 0
            )
            if backend == "toolkit":
                receipt = json.loads((run_dir / "measurement/stdout.log").read_text().strip())
                measurement["phase_elapsed_ms"] = receipt.get("phase_elapsed_ms", {})
            # Không đưa đường dẫn đầu vào, spec hay nội dung vào báo cáo.
            for key in ["command", "unit"]:
                measurement.pop(key, None)
            runs.append(measurement)
            shutil.rmtree(run_dir)
        result["phases"][backend] = summarize(runs)
    if fingerprint(original) != digest:
        raise ValueError("Original changed")
    result["source_unchanged"] = True
    return result


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--docx", required=True)
    parser.add_argument("--pptx", required=True)
    parser.add_argument("--output", required=True)
    parser.add_argument("--timeout", type=int, default=120)
    args = parser.parse_args()
    destination = Path(args.output)
    if destination.exists() or destination.is_symlink():
        parser.error("Choose a new file for the benchmark report")
    python = str(ROOT / ".venv/bin/python")
    results = []
    with tempfile.TemporaryDirectory(prefix="office-edit-suite-") as temp:
        workspace = Path(temp)
        for fmt, spec in [
            ("docx", "native/examples/brief.docx.json"),
            ("pptx", "examples/dashboard.pptx.json"),
        ]:
            source = workspace / ("ordinary." + fmt)
            subprocess.run(
                [
                    python,
                    "-P",
                    str(ROOT / "office.py"),
                    "create",
                    "--format",
                    fmt,
                    "--input",
                    str(ROOT / spec),
                    "--output",
                    str(source),
                ],
                capture_output=True,
                text=True,
                check=True,
            )
            results.append(run_case("ordinary_" + fmt, source, workspace, python, args.timeout))
        for fmt, source in [("docx", args.docx), ("pptx", args.pptx)]:
            results.append(run_case("complex_" + fmt, source, workspace, python, args.timeout))
    report = {
        "cases": results,
        "cap_bytes": 2 * 1024**3,
        "swap_bytes": 0,
        "disk_method": "10 ms polling of isolated run tree; observed lower bound, logical bytes, not blocks",
        "toolkit_phase": "CLI process including package guard, private copy, import, edit, verification and atomic publish",
        "library_phase": "fresh Python process, direct python-docx/python-pptx text replacement and save; verification outside measurement",
        "rendering": "separate; not included",
        "tokens": "UTF-8 spec bytes / 4, rounded up, not tokenizer count",
    }
    with destination.open("x", encoding="utf-8") as stream:
        stream.write(json.dumps(report, indent=2) + "\n")
    print(json.dumps({"output": args.output, "cases": len(results), "ok": True}))


if __name__ == "__main__":
    main()
