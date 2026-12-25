"""Đo tuần tự các lô chỉnh sửa qua CLI thật. Manifest và dữ liệu ở ngoài Git."""
import argparse
import hashlib
import json
from pathlib import Path
import re
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from verification import measure


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def prepare(manifest):
    plan = json.loads(manifest.read_text(encoding="utf-8"))
    if not isinstance(plan, list) or not plan:
        raise ValueError("Cần danh sách ca đo")
    names = set()
    originals = {}
    for case in plan:
        name = case["name"]
        if not re.fullmatch("[a-z0-9_-]+", name) or name in names:
            raise ValueError("Tên ca đo trùng hoặc không hợp lệ")
        names.add(name)
        src = (manifest.parent / case["source"]).resolve(strict=True)
        if src.suffix.lower() != ".xlsx":
            raise ValueError("Chỉ nhận xlsx")
        if src not in originals:
            originals[src] = digest(src)
        if originals[src] != case["sha256"]:
            raise ValueError("SHA-256 nguồn khác manifest")
        case["source"] = src
        if not isinstance(case["batches"], list) or not case["batches"]:
            raise ValueError("Thiếu lô sửa")
        for batch in case["batches"]:
            if batch.get("schema_version") != 1 or not batch.get("operations"):
                raise ValueError("Spec rỗng hoặc sai phiên bản")
    return plan, originals


def run_case(case, folder):
    source = case["source"]
    rows = []
    for i, batch in enumerate(case["batches"]):
        dest = folder / str(i)
        dest.mkdir(parents=True)
        spec = folder / f"edit-{i}.json"
        spec.write_text(json.dumps(batch, ensure_ascii=False), encoding="utf-8")
        output = dest / "output.xlsx"
        command = [sys.executable, "-P", str(ROOT / "verification/excel_edit_bench.py"),
                   "--phase", "cli", "--input", str(source), "--spec", str(spec), "--output", str(output)]
        m = measure.run(dest, command, timeout=180)
        if not m["pass_memory"]:
            return {"ok": False, "failed_batch": i, "batches": rows}
        log = json.loads((dest / "stdout.log").read_text(encoding="utf-8"))
        receipt = log["receipt"]
        verification = receipt["verification"]
        metrics = receipt["metrics"]
        if not verification["ok"] or verification["checks"] != len(batch.get("checks", [])):
            raise ValueError("Xác minh đầu ra không đủ")
        if case.get("require_calc", True) and not metrics["recalculated"]:
            raise ValueError("Thiếu bước tính lại")
        rows.append(dict(seconds=m["elapsed_seconds"], rss=m["peak_rss_bytes"],
                         cgroup=m["peak_cgroup_bytes"], writes=log["io"]["write_bytes"],
                         formulas=verification["formula_cells"], calculated=metrics["recalculated"],
                         checks=verification["checks"], phases=receipt["phase_elapsed_ms"]))
        source = output
    return {"ok": True, "batches": rows}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--runs", type=int, default=1)
    args = parser.parse_args()
    if args.runs < 1:
        parser.error("--runs phải dương")
    plan, originals = prepare(args.manifest.resolve())
    out = args.out.resolve()
    out.mkdir(mode=0o700, parents=True, exist_ok=False)
    for source in originals:
        data = subprocess.check_output([sys.executable, "-P", str(ROOT / "office.py"),
                                        "inspect", "--input", str(source), "--summary"])
        if not json.loads(data)["package"]["safe_to_edit"]:
            raise ValueError("Nguồn chưa qua kiểm tra gói")
    failed = 0
    try:
        with (out / "results.jsonl").open("x", encoding="utf-8") as stream:
            for index in range(args.runs):
                for case in plan:
                    name = case["name"]
                    row = run_case(case, out / name / str(index))
                    failed += int(not row["ok"])
                    print(json.dumps(dict(name=name, run=index, **row)), file=stream, flush=True)
                    print(name, index, row["ok"], flush=True)
    finally:
        for source, before in originals.items():
            if digest(source) != before:
                raise ValueError("Nguồn thay đổi khi đo")
    return int(bool(failed))


if __name__ == "__main__":
    sys.exit(main())
