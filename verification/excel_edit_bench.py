#!/usr/bin/env python3
"""Đo riêng patch, recalc và edit trên bản sao; không publish patch chưa tính lại."""

import argparse
import json
import os
import subprocess
from pathlib import Path
import sys
import threading
import time

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from editing import excel


def proc_io():
    return {
        k: int(v) for k, v in (line.split(":") for line in Path("/proc/self/io").read_text().splitlines())
    }


def main():
    a = argparse.ArgumentParser()
    a.add_argument("--input", required=True)
    a.add_argument("--spec", required=True)
    a.add_argument("--phase", choices=["patch", "recalculate", "edit", "cli"], required=True)
    a.add_argument("--output", required=True)
    args = a.parse_args()
    source = Path(args.input).resolve(strict=True)
    specpath = Path(args.spec).resolve(strict=True)
    output = Path(args.output).absolute()
    if output.exists() or output.is_symlink():
        raise ValueError("Benchmark output phải là file mới")
    if output.resolve() in {source, specpath}:
        raise ValueError("Output trùng input/spec")
    if any(parent.is_symlink() for parent in output.parents):
        raise ValueError("Benchmark output không đi qua symlink")
    output.parent.mkdir(mode=0o700, parents=True, exist_ok=True)
    if output.parent.stat().st_uid != os.getuid():
        raise ValueError("Benchmark directory không thuộc người chạy")
    if any(p.name not in {"measurement.time", "stdout.log", "stderr.log"} for p in output.parent.iterdir()):
        raise ValueError("Benchmark dùng directory riêng chưa có artifacts")
    output.parent.chmod(0o700)
    output = output.resolve()
    spec = json.loads(specpath.read_text())
    stop = threading.Event()
    peaks = {"peak_disk_bytes": 0, "peak_temp_bytes": 0}

    def monitor():
        while not stop.is_set():
            sizes = {}
            for p in output.parent.rglob("*"):
                try:
                    if p.is_file() and p.name not in [
                        "stdout.log",
                        "stderr.log",
                        "measurement.json",
                        "measurement.time",
                    ]:
                        sizes[p] = p.stat().st_size
                except FileNotFoundError:
                    pass
            peaks["peak_disk_bytes"] = max(peaks["peak_disk_bytes"], sum(sizes.values()))
            peaks["peak_temp_bytes"] = max(
                peaks["peak_temp_bytes"], sum(s for p, s in sizes.items() if p != output)
            )
            stop.wait(0.005)

    before = proc_io()
    t = time.monotonic()
    thread = threading.Thread(target=monitor, daemon=True)
    thread.start()
    if args.phase == "patch":
        p = excel.Package(source)
        try:
            for op in spec["operations"]:
                if op["op"] in excel.STRUCTURAL:
                    raise ValueError("Pha patch không dùng structural operations")
                excel.local_operation(p, op)
            p.save(output)
        finally:
            p.close()
        receipt = {"benchmark_only": True, "recalculated": False}
    elif args.phase == "recalculate":
        receipt = excel.recalculate(source, output)
        receipt["verification"] = excel.verify(None, output, spec)
    elif args.phase == "cli":
        result = subprocess.run(
            [
                sys.executable,
                "-P",
                str(ROOT / "office.py"),
                "edit",
                "--input",
                str(source),
                "--spec",
                str(specpath),
                "--output",
                str(output),
            ],
            capture_output=True,
            text=True,
        )
        if result.returncode:
            raise ValueError("CLI failed: " + result.stderr.strip() + " " + result.stdout.strip())
        receipt = json.loads(result.stdout)
    else:
        receipt = excel.edit(source, output, spec)
        receipt["verification"] = excel.verify(source, output, spec)
    peaks["peak_disk_bytes"] = max(peaks["peak_disk_bytes"], output.stat().st_size)
    output.chmod(0o600)
    stop.set()
    thread.join()
    elapsed = time.monotonic() - t
    after = proc_io()
    result = {
        "phase": args.phase,
        "seconds": round(elapsed, 6),
        "bytes": output.stat().st_size,
        **peaks,
        "io": {k: after[k] - before[k] for k in ("wchar", "write_bytes", "read_bytes")},
        "receipt": receipt,
    }
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
