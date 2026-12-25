"""Đo edit và baseline độc lập trong cgroup 2 GiB, không swap."""

import argparse
import importlib.util
import json
import math
from pathlib import Path
import statistics
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]


def disk_bytes(path):
    return sum(p.stat().st_size for p in Path(path).rglob("*") if p.is_file())


def measured(directory, command, timeout):
    loader = importlib.util.spec_from_file_location("office_measure", ROOT / "verification/measure.py")
    measure = importlib.util.module_from_spec(loader)
    loader.loader.exec_module(measure)
    return measure.run(directory, command, 2048, timeout, cwd=Path.cwd())


def summarize(runs):
    return {
        "runs": len(runs),
        "median_elapsed_seconds": statistics.median(r["elapsed_seconds"] for r in runs),
        "median_peak_rss_bytes": statistics.median(r["peak_rss_bytes"] for r in runs),
        "median_peak_cgroup_bytes": statistics.median(r["peak_cgroup_bytes"] for r in runs),
        "all_pass_memory": all(r["pass_memory"] for r in runs),
        "memory_max_bytes": 2 * 1024**3,
        "swap_max_bytes": 0,
        "measurements": runs,
    }


def benchmark(args):
    if type(args.runs) is not int or not 3 <= args.runs <= 30:
        raise ValueError("benchmark runs must be 3..30")
    from editing.core import read_json, validate_spec

    source = Path(args.input).resolve(strict=True)
    spec = Path(args.spec).resolve(strict=True)
    validate_spec(read_json(spec))
    measurements = []
    peak_disk = 0
    with tempfile.TemporaryDirectory(prefix="office-benchmark-") as temp:
        temp = Path(temp)
        for index in range(args.runs):
            output = temp / ("run-" + str(index) + source.suffix)
            command = [
                sys.executable,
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
                str(args.timeout),
            ]
            result = measured(temp / ("measure-" + str(index)), command, args.timeout + 10)
            if not result.get("pass_memory"):
                raise ValueError("Measured edit failed: " + json.dumps(result))
            measurements.append(result)
            peak_disk = max(peak_disk, disk_bytes(temp))
            output.unlink()
        # Độ biến thiên trên 10% dẫn tới hai lượt bổ sung cho mặc định ba lượt.
        times = [r["elapsed_seconds"] for r in measurements]
        if args.runs == 3 and (max(times) - min(times)) / statistics.median(times) > 0.1:
            for index in range(3, 5):
                output = temp / ("run-" + str(index) + source.suffix)
                result = measured(
                    temp / ("measure-" + str(index)),
                    [
                        sys.executable,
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
                        str(args.timeout),
                    ],
                    args.timeout + 10,
                )
                if not result.get("pass_memory"):
                    raise ValueError("Measured edit failed: " + json.dumps(result))
                measurements.append(result)
                peak_disk = max(peak_disk, disk_bytes(temp))
                output.unlink()
    result = summarize(measurements)
    result.update(
        command="benchmark",
        phase="edit_and_verify",
        input_bytes=source.stat().st_size,
        spec_bytes=spec.stat().st_size,
        token_approximation=math.ceil(spec.stat().st_size / 4),
        token_method="UTF-8 bytes / 4 rounded up; estimate, not tokenizer count",
        peak_observed_temp_disk_bytes=peak_disk,
        disk_method="sample after each command; lower bound, excludes transient backend and renderer files",
        rendering="separate phase; not measured here",
    )
    return result


def baseline(source, spec, output):
    """Baseline chỉ thay text bằng thư viện chuẩn; cùng nghĩa ở fixture benchmark."""
    source = Path(source)
    operations = json.loads(Path(spec).read_text())["operations"]
    if source.suffix == ".docx":
        from docx import Document

        document = Document(source)
        nodes = document.element.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t")
    elif source.suffix == ".pptx":
        from pptx import Presentation

        document = Presentation(source)
        nodes = (
            node
            for slide in document.slides
            for node in slide._element.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t")
        )
    else:
        raise ValueError("Comparative baseline supports DOCX/PPTX")
    nodes = list(nodes)
    for op in operations:
        if op["op"] != "replace_text":
            raise ValueError("Baseline only supports replace_text")
        find = op.get("find", op.get("old"))
        replacement = op.get("replace", op.get("new"))
        if not isinstance(find, str) or not isinstance(replacement, str):
            raise ValueError("Baseline replacement fields invalid")
        for node in nodes:
            if node.text:
                node.text = node.text.replace(find, replacement)
    document.save(output)
    print(
        json.dumps(
            {
                "backend": "python-docx" if source.suffix == ".docx" else "python-pptx",
                "output_bytes": Path(output).stat().st_size,
            }
        )
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--baseline", action="store_true")
    parser.add_argument("--input", required=True)
    parser.add_argument("--spec", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args()
    if not args.baseline:
        parser.error("--baseline required; general benchmark uses office.py benchmark")
    baseline(args.input, args.spec, args.output)
