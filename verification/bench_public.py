#!/usr/bin/env python3
"""Reproducible benchmark on invented data: the toolkit against openpyxl, python-docx and python-pptx.

Linux with a systemd user session. Every run is a new process in a 2 GiB cgroup without swap.
Usage: .venv/bin/python -P verification/bench_public.py --output results.json [--runs 3]
"""
import argparse
import json
from pathlib import Path
import platform
import statistics
import subprocess
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
OFFICE = [sys.executable, "-P", str(ROOT / "office.py")]
ROWS = 10_000
VERSION = json.loads((ROOT / "package.json").read_text(encoding="utf-8"))["version"]


def office(*args):
    done = subprocess.run([*OFFICE, *map(str, args)], capture_output=True, text=True)
    if done.returncode:
        raise SystemExit(f"office.py {args[0]} failed: {done.stderr}")
    return json.loads(done.stdout)


# --- Library baselines, each started as its own process ---------------------

def lib_set(source, output, *cells):
    import openpyxl
    book = openpyxl.load_workbook(source)
    for cell in cells:
        book["Data"][cell] = 999
    book.save(output)


def lib_set_recalc(source, output, *cells):
    middle = Path(output).with_name("middle.xlsx")
    lib_set(source, middle, *cells)
    office("recalculate", "--input", middle, "--output", output)


def lib_insert(source, output):
    import openpyxl
    book = openpyxl.load_workbook(source)
    book["Data"].insert_rows(2)
    book.save(output)


def lib_read(source):
    import openpyxl
    sheet = openpyxl.load_workbook(source).active
    print(sum(cell.value is not None for row in sheet.iter_rows() for cell in row))


def lib_text(source, output, old, new):
    if source.endswith(".docx"):
        import docx
        document = docx.Document(source)
        paragraphs = document.paragraphs
    else:
        import pptx
        document = pptx.Presentation(source)
        paragraphs = [p for slide in document.slides for shape in slide.shapes
                      if shape.has_text_frame for p in shape.text_frame.paragraphs]
    for run in (run for p in paragraphs for run in p.runs if old in run.text):
        run.text = run.text.replace(old, new)
        break
    else:
        raise SystemExit("Text not found")
    document.save(output)


# --- Fixtures ----------------------------------------------------------------

def number(row, col, value):
    return {"at": {"row": row, "col": col}, "value": {"type": "number", "number": value}}


def formula(row, col, text):
    return {"at": {"row": row, "col": col}, "value": {"type": "formula", "formula": text}}


def create(folder, name, spec):
    path = folder / (name + ".json")
    path.write_text(json.dumps(spec), encoding="utf-8")
    output = folder / (name + ".xlsx")
    office("create", "--format", "xlsx", "--input", path, "--output", output)
    return output


def fixtures(folder):
    cells = []
    for i in range(ROWS):
        cells += [number(i, 0, i % 97 + 1), number(i, 1, i % 13 + 1),
                  formula(i, 2, f"=A{i + 1}*B{i + 1}"), formula(i, 3, f"=C{i + 1}*2")]
    total = [formula(0, 0, f"=SUM(Data!D1:D{ROWS})")]
    book = create(folder, "formulas-raw", {"schema_version": 1, "sheets": [
        {"name": "Data", "cells": cells}, {"name": "Total", "cells": total}]})
    ready = folder / "formulas.xlsx"
    office("recalculate", "--input", book, "--output", ready)
    # 300 values, but one formatted cell stretches the declared range to A1:Z50000.
    sparse = create(folder, "stretched", {
        "schema_version": 1, "formats": [{"name": "bold", "font": {"bold": True}}],
        "sheets": [{"name": "Data", "cells": [number(i, 0, i) for i in range(300)] + [
            {"at": {"row": 49_999, "col": 25}, "value": {"type": "blank"}, "format": "bold"}]}]})
    files = {"formulas": ready, "stretched": sparse, "create": folder / "formulas-raw.json"}
    for kind, spec in (("docx", "native/examples/brief.docx.json"), ("pptx", "examples/dashboard.pptx.json")):
        files[kind] = folder / ("sample." + kind)
        office("create", "--format", kind, "--input", ROOT / spec, "--output", files[kind])
    return files


# --- Measurement -------------------------------------------------------------

def values(path, *cells):
    import openpyxl
    book = openpyxl.load_workbook(path, data_only=True, read_only=True)
    return [book[sheet][cell].value for sheet, cell in cells]


def measure(folder, label, runs, steps):
    """steps(run_folder) returns the commands of one run, in order; times add up, peaks take the maximum."""
    from verification import measure as meter
    rows, last = [], None
    for index in range(runs):
        last = folder / f"{label}-{index}"
        last.mkdir()
        parts = []
        for step, command in enumerate(steps(last)):
            result = meter.run(last / f"m{step}", [str(c) for c in command], timeout=180)
            if not result["pass_memory"]:
                raise SystemExit(f"{label} failed: " + (last / f"m{step}/stderr.log").read_text()[-500:])
            parts.append(result)
        rows.append((sum(p["elapsed_seconds"] for p in parts), max(p["peak_cgroup_bytes"] for p in parts)))
    times = [r[0] for r in rows]
    summary = {"seconds": round(statistics.median(times), 3), "min": round(min(times), 3), "max": round(max(times), 3),
               "peak_mib": round(statistics.median(r[1] for r in rows) / 2**20, 1), "runs": runs}
    print(label, summary, file=sys.stderr, flush=True)
    return summary, last


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--runs", type=int, default=3)
    parser.add_argument("--label", nargs=2, metavar=("EN", "VI"), default=[VERSION, VERSION],
                        help="Version name shown on the charts, in English and Vietnamese")
    args = parser.parse_args()
    if args.output.exists():
        parser.error("Choose a new output file")
    lib = [sys.executable, "-P", str(Path(__file__).resolve()), "--library"]
    results, checks = {}, {}
    with tempfile.TemporaryDirectory(prefix="office-bench-") as temp:
        folder = Path(temp)
        files = fixtures(folder)
        book = files["formulas"]

        def spec(name, *operations):
            path = folder / (name + ".json")
            path.write_text(json.dumps({"schema_version": 1, "operations": list(operations)}), encoding="utf-8")
            return path

        def sets(*cells):
            return {"op": "set_cells", "sheet": "Data", "cells": {c: 999 for c in cells}}

        def edit(source, specs):
            def steps(run):
                previous, commands = source, []
                for i, path in enumerate(specs):
                    output = run / f"out{i}{source.suffix}"
                    commands.append([*OFFICE, "edit", "--input", previous, "--spec", path, "--output", output])
                    previous = output
                return commands
            return steps

        def bench(label, steps):
            results[label], last = measure(folder, label, args.runs, steps)
            return last

        three = ("A1", "A5000", "A10000")
        bench("read_stretched_toolkit", lambda run: [[*OFFICE, "read", "--input", files["stretched"]]])
        bench("read_stretched_openpyxl", lambda run: [[*lib, "read", files["stretched"]]])
        bench("create_40000_cells", lambda run: [[*OFFICE, "create", "--format", "xlsx", "--input", files["create"],
                                                  "--output", run / "out.xlsx"]])
        batch = bench("edit_3_cells_one_batch", edit(book, [spec("batch", *(sets(c) for c in three))]))
        single = bench("edit_3_cells_three_batches", edit(book, [spec("one" + c, sets(c)) for c in three]))
        plain = bench("openpyxl_save_only", lambda run: [[*lib, "set", book, run / "out0.xlsx", *three]])
        recalc = bench("openpyxl_then_recalculate", lambda run: [[*lib, "set-recalc", book, run / "out0.xlsx", *three]])
        insert = bench("insert_row_toolkit", edit(book, [spec("insert", {"op": "insert_rows", "sheet": "Data", "index": 2})]))
        lib_insert_run = bench("insert_row_openpyxl", lambda run: [[*lib, "insert", book, run / "out0.xlsx"]])
        for kind, old in (("docx", "Kế hoạch triển khai"), ("pptx", "KẾT QUẢ QUÝ")):
            path = spec("text-" + kind, {"op": "replace_text", "find": old, "replace": old + " 2"})
            bench("replace_text_" + kind + "_toolkit", edit(files[kind], [path]))
            bench("replace_text_" + kind + "_library",
                  lambda run, k=kind, o=old: [[*lib, "text", files[k], run / ("out0." + k), o, o + " 2"]])

        total = ("Total", "A1")
        before = values(book, total)[0]
        expected = before + sum(2 * (999 - a) * b for a, b in (
            ((i % 97 + 1), (i % 13 + 1)) for i in (0, 4999, 9999)))
        checks["total_after_edit"] = {
            "expected": expected, "toolkit_one_batch": values(batch / "out0.xlsx", total)[0],
            "toolkit_three_batches": values(single / "out2.xlsx", total)[0],
            "openpyxl_save_only": values(plain / "out0.xlsx", total)[0],
            "openpyxl_then_recalculate": values(recalc / "out0.xlsx", total)[0]}
        # Recalculate the openpyxl result so that both totals come from the same engine.
        office("recalculate", "--input", lib_insert_run / "out0.xlsx", "--output", folder / "insert-check.xlsx")
        checks["total_after_insert_row"] = {
            "expected": before, "toolkit": values(insert / "out0.xlsx", total)[0],
            "openpyxl_after_recalculation": values(folder / "insert-check.xlsx", total)[0]}
    import docx, openpyxl, pptx
    cpu = next((line.split(":", 1)[1].strip() for line in Path("/proc/cpuinfo").read_text().splitlines()
                if line.startswith("model name")), "unknown")
    report = {"label": dict(zip(("en", "vi"), args.label)), "system": {"cpu": cpu, "os": platform.system(), "python": platform.python_version(),
                         "openpyxl": openpyxl.__version__, "python_docx": docx.__version__,
                         "python_pptx": pptx.__version__}, "results": results, "checks": checks}
    args.output.write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(report, indent=2))


if __name__ == "__main__":
    if sys.argv[1:2] == ["--library"]:
        {"read": lib_read, "set": lib_set, "set-recalc": lib_set_recalc, "insert": lib_insert,
         "text": lib_text}[sys.argv[2]](*sys.argv[3:])
    else:
        main()
