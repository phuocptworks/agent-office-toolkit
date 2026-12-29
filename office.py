#!/usr/bin/env python3
"""Portable launcher for generation and verified editing of Office files."""

import argparse
import json
import math
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time

# Chỉ thêm thư mục code tin cậy; giữ -P cho đường dẫn làm việc.
ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


def binary(name):
    override = os.environ.get("OFFICE_" + name.upper())
    found = shutil.which(override or name)
    if not found:
        raise ValueError(f"{name} not found; set OFFICE_{name.upper()} or install it on PATH")
    return found


def native():
    p = ROOT / "native/target/release" / ("office-native.exe" if os.name == "nt" else "office-native")
    if not p.is_file():
        raise ValueError("Native backend missing; run office.py build first")
    return str(p)


def doctor():
    result = {"toolkit": str(ROOT), "python": sys.executable}
    for name in ["cargo", "node", "npm", "soffice"]:
        try:
            exe = binary(name)
            p = subprocess.run([exe, "--version"], capture_output=True, text=True, timeout=15)
            result[name] = {
                "path": exe,
                "version": p.stdout.strip().splitlines()[:1],
                "ok": p.returncode == 0,
            }
        except (ValueError, subprocess.TimeoutExpired) as e:
            result[name] = {"ok": False, "reason": str(e)}
    result["native_ready"] = (
        ROOT / "native/target/release" / ("office-native.exe" if os.name == "nt" else "office-native")
    ).is_file()
    result["pptx_dependency_ready"] = (ROOT / "node_modules/pptxgenjs/package.json").is_file()
    result["editing"] = editing_readiness()
    print(json.dumps(result, ensure_ascii=False, indent=2))


def build():
    subprocess.run(
        [
            binary("cargo"),
            "build",
            "--manifest-path",
            str(ROOT / "native/Cargo.toml"),
            "--locked",
            "--release",
            "--jobs",
            os.environ.get("CARGO_BUILD_JOBS", "2"),
        ],
        check=True,
        stdout=sys.stderr,
    )
    subprocess.run(
        [binary("npm"), "ci", "--ignore-scripts", "--no-audit", "--no-fund"],
        cwd=ROOT,
        check=True,
        stdout=sys.stderr,
    )


def finite_float(value):
    number = float(value)
    if not math.isfinite(number):
        raise ValueError("JSON number must be finite")
    return number


def create(args):
    spec = Path(args.input).resolve(strict=True)
    from editing.core import check_output, publish, run_process

    output = check_output(spec, args.output, args.force, "." + args.format)
    from editing.core import fingerprint

    destination_hash = fingerprint(output) if output.exists() else None
    # Validate input JSON before launching, including nonstandard NaN/Infinity.
    with spec.open(encoding="utf-8") as f:
        data = json.load(
            f,
            parse_float=finite_float,
            parse_constant=lambda s: (_ for _ in ()).throw(ValueError(f"Invalid JSON constant {s}")),
        )
    native_kind = args.format
    if args.format == "xlsx":
        version = data.get("schema_version") if isinstance(data, dict) else None
        if type(version) is not int or version not in (1, 2):
            raise ValueError("XLSX schema_version must be 1 or 2")
        if version == 2:
            native_kind = "xlsx-compact"
    # Release the launcher copy before the backend parses large input files.
    del data
    start = time.monotonic()
    # Same filesystem staging prevents incomplete outputs on backend failure.
    with tempfile.TemporaryDirectory(prefix=".office-", dir=output.parent) as temp:
        staged = Path(temp) / output.name
        command = (
            [binary("node"), str(ROOT / "pptx.cjs"), str(spec), str(staged)]
            if args.format == "pptx"
            else [native(), native_kind, str(spec), str(staged)]
        )
        stdout = run_process(command, args.timeout)
        if not staged.is_file() or staged.stat().st_size == 0:
            raise ValueError("Backend returned no file")
        metrics = json.loads(stdout)
        check_output(spec, output, args.force, "." + args.format)
        if (fingerprint(output) if output.exists() else None) != destination_hash:
            raise ValueError("Destination changed during operation; output not published")
        backup = publish(staged, output, args.force)
        if backup:
            metrics["backup"] = backup
        metrics.update(
            output=str(output),
            bytes=output.stat().st_size,
            total_elapsed_ms=round((time.monotonic() - start) * 1000, 3),
        )
    print(json.dumps(metrics, ensure_ascii=False))


def editing_python():
    override = os.environ.get("OFFICE_PYTHON")
    if override:
        found = shutil.which(override)
        if not found:
            raise ValueError("OFFICE_PYTHON executable not found")
        return found
    if os.environ.get("OFFICE_USE_SYSTEM_PYTHON") == "1":
        return sys.executable
    candidate = ROOT / ".venv" / ("Scripts/python.exe" if os.name == "nt" else "bin/python")
    return str(candidate) if candidate.is_file() else sys.executable


def editing_readiness():
    executable = editing_python()
    probe = subprocess.run(
        [
            executable,
            "-P",
            "-c",
            'import json,openpyxl,docx,pptx,lxml,defusedxml,PIL; print(json.dumps({"openpyxl":openpyxl.__version__,"python_docx":docx.__version__,"python_pptx":pptx.__version__,"lxml":lxml.__version__,"Pillow":PIL.__version__}))',
        ],
        capture_output=True,
        text=True,
        timeout=15,
    )
    modules = {name: (ROOT / "editing" / (name + ".py")).is_file() for name in ["excel", "word", "slides"]}
    ready = {name: probe.returncode == 0 and exists for name, exists in modules.items()}
    calculation = {"ready": False, "reason": "Editing dependencies or Excel module unavailable"}
    if ready["excel"]:
        try:
            runtime = subprocess.run(
                [
                    executable,
                    "-P",
                    "-c",
                    "import sys,json; sys.path.insert(0,"
                    + repr(str(ROOT))
                    + "); from editing.excel import _runtime; print(json.dumps(_runtime()))",
                ],
                capture_output=True,
                text=True,
                timeout=15,
            )
            if runtime.returncode:
                raise ValueError("Unable to discover isolated UNO runtime")
            soffice, uno_python = json.loads(runtime.stdout)
            uno_probe = subprocess.run(
                [uno_python, "-c", 'import uno; print("ready")'], capture_output=True, text=True, timeout=15
            )
            calculation = {
                "ready": uno_probe.returncode == 0 and bool(shutil.which(soffice)),
                "soffice": soffice,
                "uno_python": uno_python,
                "reason": None if uno_probe.returncode == 0 else "UNO import failed",
            }
        except (ValueError, OSError, subprocess.SubprocessError) as exc:
            calculation = {"ready": False, "reason": str(exc)}
    return {
        "python": executable,
        "ready": ready,
        "dependencies_ready": probe.returncode == 0,
        "versions": json.loads(probe.stdout) if probe.returncode == 0 else {},
        "reason": None
        if probe.returncode == 0
        else "Install editing/requirements.txt in toolkit .venv or configure OFFICE_PYTHON",
        "modules": modules,
        "xlsx_calculation": calculation,
        "recalculation_requires": "soffice and working isolated UNO runtime; see EDIT-XLSX.md",
        "render_requires": "soffice",
    }


def run_script(args):
    """Chạy script tạm với trần RAM; stdout, stderr và exit code của script giữ nguyên."""
    import signal
    from editing.limits import OOM_CODES, cap, parse_size

    limit = parse_size(args.memory)
    if limit is None:
        raise ValueError("run always needs a memory limit")
    if args.script != "-" and not Path(args.script).is_file():
        raise ValueError("Script not found: " + args.script)
    command, kind = cap([editing_python(), "-P", args.script, *args.script_args], limit)
    if kind is None:
        # Windows chưa có trần RAM; chỉ có timeout bảo vệ.
        print(json.dumps({"warning": "No memory cap on this platform; only the timeout applies"}), file=sys.stderr)
    process = subprocess.Popen(command, start_new_session=os.name == "posix")
    try:
        code = process.wait(timeout=args.timeout)
    except BaseException as exc:
        if os.name == "posix":
            try:
                os.killpg(process.pid, signal.SIGKILL)
            except ProcessLookupError:
                pass
        else:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(process.pid)], capture_output=True)
        process.wait()
        if isinstance(exc, subprocess.TimeoutExpired):
            raise ValueError(f"Script exceeded the {args.timeout:g}s timeout and was stopped") from exc
        raise
    if code in OOM_CODES:
        raise ValueError(
            f"Script was killed (exit {code}), most likely by the {args.memory} memory limit. "
            "Do not rerun it unchanged: ws.iter_rows() creates every cell in the declared range. "
            "Use office.py read, or iterate ws._cells"
        )
    return code


class JsonParser(argparse.ArgumentParser):
    def error(self, message):
        raise ValueError(message)


def main():
    parser = JsonParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True, parser_class=JsonParser)
    sub.add_parser("doctor", help="Check local runtimes; no installation")
    sub.add_parser("build", help="Build pinned Rust binary and install locked Node packages")
    p = sub.add_parser("create", help="Create a new Office file from backend JSON")
    p.add_argument("--format", choices=["xlsx", "docx", "pptx"], required=True)
    p.add_argument("--input", required=True)
    p.add_argument("--output", required=True)
    p.add_argument("--force", action="store_true")
    p.add_argument("--timeout", type=float, default=120)
    p = sub.add_parser("run", help="Run an ad hoc Python script under a memory cap")
    p.add_argument("--memory", default="2G", help="Hard cap such as 512M or 2G (default 2G)")
    p.add_argument("--timeout", type=float, default=120)
    p.add_argument("script", help="Path to a .py file, or - to read the script from stdin")
    p.add_argument("script_args", nargs=argparse.REMAINDER)
    for command in ["inspect", "read", "edit", "verify", "recalculate", "render", "compare", "benchmark"]:
        p = sub.add_parser(command)
        p.add_argument("--input", required=True)
        p.add_argument("--timeout", type=float, default=120)
        if command == "inspect":
            p.add_argument("--summary", action="store_true")
        if command == "read":
            p.add_argument("--sheet", action="append", help="Sheet name; repeat for several sheets")
            p.add_argument("--range", help="XLSX cells A1:H40, DOCX blocks 10:40 or PPTX slides 2:5")
            p.add_argument("--find", help="Only cells, blocks or shapes containing this text")
            p.add_argument("--styles", action="store_true", help="Add color, bold, fill and rich text runs")
            p.add_argument("--layout", action="store_true",
                           help="XLSX: column widths, row heights, freeze, print setup, validations, comments")
            p.add_argument("--limit", type=int, default=5000, help="Maximum items returned (default 5000)")
        if command == "render":
            p.add_argument("--pages", help="PNG output only: 3 or 2-5 (default all pages)")
            p.add_argument("--dpi", type=int, default=110, help="PNG resolution (default 110)")
        if command == "compare":
            p.add_argument("--against", required=True, help="Older file of the same format")
            p.add_argument("--by-position", action="store_true", help="XLSX: compare cells at fixed addresses")
            p.add_argument("--report", help="Write a readable Markdown report")
            p.add_argument("--lang", choices=("vi", "en"), default="en")
            p.add_argument("--force", action="store_true")
            p.add_argument("--styles", action="store_true", help="XLSX: also compare color, bold, fill and number format")
            p.add_argument("--limit", type=int, default=500, help="Maximum differences returned (default 500)")
        if command in {"edit", "benchmark"}:
            p.add_argument("--spec", required=True)
        if command == "verify":
            p.add_argument("--source")
            p.add_argument("--spec")
        if command in {"edit", "recalculate", "render"}:
            p.add_argument("--output", required=True)
            p.add_argument("--force", action="store_true")
        if command == "benchmark":
            p.add_argument("--runs", type=int, default=3)
    p = sub.add_parser("_worker", help=argparse.SUPPRESS)
    p.add_argument("task")
    args = parser.parse_args()
    if getattr(args, "timeout", None) is not None and (not math.isfinite(args.timeout) or args.timeout <= 0):
        raise ValueError("timeout must be finite and positive")
    if args.command == "doctor":
        doctor()
    elif args.command == "build":
        # Giữ stdout cho receipt JSON, chuyển log build sang stderr.
        from contextlib import redirect_stdout

        with redirect_stdout(sys.stderr):
            build()
        print(json.dumps({"command": "build", "ok": True}))
    elif args.command == "create":
        create(args)
    elif args.command == "run":
        raise SystemExit(run_script(args))
    else:
        executable = editing_python()
        if os.path.abspath(executable) != os.path.abspath(sys.executable):
            completed = subprocess.run(
                [executable, "-P", str(ROOT / "office.py"), *sys.argv[1:]],
                env=dict(os.environ, OFFICE_USE_SYSTEM_PYTHON="1", OFFICE_PYTHON=executable),
            )
            raise SystemExit(completed.returncode)
        from editing.core import dispatch, read_json, worker

        if args.command == "_worker":
            result = worker(read_json(args.task))
        elif args.command == "benchmark":
            from verification.bench_edit import benchmark

            result = benchmark(args)
        else:
            result = dispatch(args)
        print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        # Lỗi backend giữ dạng JSON và không lộ Python traceback.
        error = {"ok": False, "error": str(e), "error_type": type(e).__name__}
        print(json.dumps(error, ensure_ascii=False), file=sys.stderr)
        sys.exit(1)
