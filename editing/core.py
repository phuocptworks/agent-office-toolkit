"""Điều phối bản sao riêng tư, timeout và công bố kết quả nguyên tử."""

import hashlib
import importlib
import json
import math
import os
from pathlib import Path
import shutil
import signal
import stat
import subprocess
import sys
import tempfile
import time
import uuid
from .limits import OOM_CODES, cap, worker_limit
from .package import inspect_package, require_safe

ROOT = Path(__file__).resolve().parents[1]
MODULES = {".xlsx": "excel", ".docx": "word", ".pptx": "slides"}


def read_json(path):
    def invalid(value):
        raise ValueError("JSON numbers must be finite")

    def pairs(items):
        result = {}
        for key, value in items:
            if key in result:
                raise ValueError("Duplicate JSON key: " + key)
            result[key] = value
        return result

    data = json.loads(Path(path).read_text(encoding="utf-8"), parse_constant=invalid, object_pairs_hook=pairs)

    def finite(value):
        if isinstance(value, float) and not math.isfinite(value):
            invalid(value)
        if isinstance(value, dict):
            for item in value.values():
                finite(item)
        if isinstance(value, list):
            for item in value:
                finite(item)

    finite(data)
    return data


def validate_spec(spec, editing=True):
    if not isinstance(spec, dict) or set(spec) - {"schema_version", "operations", "checks"}:
        raise ValueError("Unknown spec keys or invalid spec object")
    if type(spec.get("schema_version")) is not int or spec["schema_version"] != 1:
        raise ValueError("schema_version must be integer 1")
    operations = spec.get("operations")
    if not isinstance(operations, list) or (editing and not operations):
        raise ValueError("operations must be a nonempty list for edits")
    if any(not isinstance(op, dict) or not isinstance(op.get("op"), str) for op in operations):
        raise ValueError("Each operation must contain an op string")
    if "checks" in spec and (
        not isinstance(spec["checks"], list) or any(not isinstance(c, dict) for c in spec["checks"])
    ):
        raise ValueError("checks must be a list of objects")
    return spec


def run_process(command, timeout, **kwargs):
    if not math.isfinite(timeout) or timeout <= 0:
        raise ValueError("timeout must be finite and positive")
    process = subprocess.Popen(
        command,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        start_new_session=os.name == "posix",
        **kwargs,
    )
    try:
        stdout, stderr = process.communicate(timeout=timeout)
    except BaseException:
        if os.name == "posix":
            try:
                os.killpg(process.pid, signal.SIGKILL)
            except ProcessLookupError:
                pass
        else:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(process.pid)], capture_output=True)
            process.kill()
        process.communicate()
        raise
    if process.returncode:
        message = stderr.strip() or stdout.strip() or "Worker failed: " + str(process.returncode)
        if process.returncode in OOM_CODES and not stderr.strip():
            message = (
                f"Worker was killed (exit {process.returncode}), most likely by the memory limit; "
                "set OFFICE_MEMORY_MAX (for example 8G) only if the file really needs more"
            )
        try:
            structured = json.loads(message)
            if isinstance(structured, dict) and "error" in structured:
                message = structured["error"]
        except (ValueError, TypeError):
            pass
        raise ValueError(message)
    return stdout


def module(source):
    suffix = Path(source).suffix.lower()
    if suffix not in MODULES:
        raise ValueError("Unsupported Office extension")
    return importlib.import_module("editing." + MODULES[suffix])


def fingerprint(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def check_output(source, output, force=False, extension=None):
    output = Path(os.path.abspath(output))
    if extension and output.suffix.lower() != extension:
        raise ValueError("Output extension must match " + extension)
    if not output.parent.is_dir():
        raise ValueError("Output parent directory does not exist")
    for path in [output, *output.parents]:
        if path.is_symlink():
            raise ValueError("Refusing symlink output or parent")
    if source:
        source = Path(source)
        if source.is_symlink():
            raise ValueError("Refusing symlink input")
        if output == source.resolve() or (output.exists() and os.path.samefile(source, output)):
            raise ValueError("Input and output must be different files (including aliases)")
    if output.exists():
        if not output.is_file():
            raise ValueError("Output must be a regular file")
        if not force:
            raise ValueError("Output already exists; choose a new path or pass --force")
    return output


def publish(staged, output, force=False):
    backup = None
    if output.is_symlink():
        raise ValueError("Refusing symlink output")
    if output.exists() and force:
        if not output.is_file():
            raise ValueError("Output must be a regular file")
        backup = output.with_name(output.name + ".backup-" + uuid.uuid4().hex)
        # Bản sao độc lập tránh sửa backup qua hardlink sau khi công bố.
        fd = os.open(backup, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "wb") as stream, output.open("rb") as old:
            shutil.copyfileobj(old, stream)
        os.chmod(staged, stat.S_IMODE(output.stat().st_mode) & 0o777)
    else:
        os.chmod(staged, 0o600)
    with Path(staged).open("rb") as stream:
        os.fsync(stream.fileno())
    if force:
        os.replace(staged, output)
    else:
        try:
            os.link(staged, output)
        except OSError as exc:
            raise ValueError("Atomic creation requires hard-link support; output not published") from exc
    return str(backup) if backup else None


def _is_pdf(path):
    if not path.is_file():
        return False
    with path.open("rb") as stream:
        return stream.read(5) == b"%PDF-"


def _pages(pdf, options):
    """Xuất trang PDF thành PNG trong thư mục riêng; trả danh sách [số trang, tên file]."""
    folder, first, last, dpi = Path(options["folder"]), options["first"], options["last"], options["dpi"]
    tool = shutil.which("pdftoppm")
    if tool:
        command = [tool, "-png", "-r", str(dpi), "-f", str(first)] + (["-l", str(last)] if last else [])
        done = subprocess.run([*command, str(pdf), str(folder / "page")], capture_output=True, text=True)
        if done.returncode:
            raise ValueError("pdftoppm failed: " + done.stderr.strip()[-300:])
    else:
        try:
            import pypdfium2
        except ImportError as exc:
            raise ValueError("PNG output needs pdftoppm (poppler) on PATH or the pypdfium2 package") from exc
        document = pypdfium2.PdfDocument(str(pdf))
        for number in range(first, min(last or len(document), len(document)) + 1):
            document[number - 1].render(scale=dpi / 72).to_pil().save(folder / f"page-{number}.png")
    pages = sorted((int(x.stem.rsplit("-", 1)[1]), x.name) for x in folder.glob("page-*.png"))
    if not pages:
        raise ValueError("No page in the requested range")
    return pages


def _png_options(args):
    if not 20 <= args.dpi <= 600:
        raise ValueError("dpi must be between 20 and 600")
    first, last = 1, None
    if args.pages:
        try:
            start, dash, end = args.pages.partition("-")
            first, last = int(start), int(end) if dash else int(start)
        except ValueError:
            first, last = 0, 0
        if not 1 <= first <= last:
            raise ValueError("pages must look like 3 or 2-5")
    return {"first": first, "last": last, "dpi": args.dpi}


def worker(task):
    action = task["action"]
    source = Path(task["source"])
    if "staged" in task:
        staged = Path(task["staged"])
        if (
            not source.parent.name.startswith(".office-")
            or staged.parent != source.parent
            or staged.name != "result" + staged.suffix.lower()
            or staged.is_symlink()
            or source.name != "source" + source.suffix.lower()
            or source.is_symlink()
            or staged.exists()
            or (stat.S_IMODE(source.parent.stat().st_mode) & 0o077)
        ):
            raise ValueError("Worker output must stay inside its private staging directory")
    if action == "inspect":
        package = inspect_package(source)
        return {
            "package": package,
            "content": package["inventory"]
            if task.get("summary")
            else (module(source).inspect(source) if package["safe_to_edit"] else None),
        }
    if action == "read":
        # Kiểm ZIP/XML độc hại, nhưng vẫn cho đọc file có macro hoặc khóa.
        package = inspect_package(source)
        if source.suffix.lower() == ".xlsx":
            from .excel_read import read
        elif source.suffix.lower() == ".docx":
            from .doc_read import read_docx as read
        else:
            from .doc_read import read_pptx as read
        return {"risks": package["risks"], "content": read(source, task.get("read"))}
    if action == "compare":
        from .compare import compare

        for path in (source, Path(task["original"])):
            inspect_package(path)
        return compare(Path(task["original"]), source, task["compare"])
    if action == "render" and source.suffix.lower() == ".pdf":
        return {"backend": "pdf", "pages": _pages(source, task["png"])}
    if action == "verify":
        package = inspect_package(source)
        if task.get("original"):
            inspect_package(Path(task["original"]))
        return {
            "package": package,
            "verification": module(source).verify(
                Path(task["original"]) if task.get("original") else None, source, task.get("spec")
            ),
        }
    if action == "render":
        risks = require_safe(source, render=True)["risks"]
        destination = Path(task["staged"])
        with tempfile.TemporaryDirectory(prefix="office-render-") as temp:
            temp = Path(temp)
            profile = temp / "profile"
            user = profile / "user"
            user.mkdir(parents=True)
            (user / "registrymodifications.xcu").write_text(
                """<?xml version="1.0"?><oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item><item oor:path="/org.openoffice.Office.Calc/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item><item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>0</value></prop></item></oor:items>"""
            )
            executable = shutil.which(os.environ.get("OFFICE_SOFFICE", "soffice"))
            if not executable:
                raise ValueError("soffice not found")
            result = subprocess.run(
                [
                    executable,
                    "-env:UserInstallation=" + profile.as_uri(),
                    "--headless",
                    "--nologo",
                    "--nodefault",
                    "--nofirststartwizard",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(temp),
                    str(source),
                ],
                capture_output=True,
                text=True,
            )
            pdf = temp / (source.stem + ".pdf")
            if result.returncode or not _is_pdf(pdf):
                raise ValueError("LibreOffice did not produce a valid PDF")
            if task.get("png"):
                return {"backend": "libreoffice", "risks": risks, "pages": _pages(pdf, task["png"])}
            shutil.copyfile(pdf, destination)
            return {"backend": "libreoffice", "risks": risks, "bytes": destination.stat().st_size}
    clock = time.monotonic()
    require_safe(source)
    phase = {"guard_input_ms": round((time.monotonic() - clock) * 1000, 3)}
    staged = Path(task["staged"])
    clock = time.monotonic()
    backend = module(source)
    phase["backend_import_ms"] = round((time.monotonic() - clock) * 1000, 3)
    clock = time.monotonic()
    if action == "edit":
        metrics = backend.edit(source, staged, task["spec"])
    elif action == "recalculate":
        metrics = backend.recalculate(source, staged)
    else:
        raise ValueError("Unknown worker action")
    phase["edit_ms"] = round((time.monotonic() - clock) * 1000, 3)
    if not staged.is_file() or staged.stat().st_size == 0:
        raise ValueError("Backend returned no file")
    clock = time.monotonic()
    require_safe(staged)
    phase["guard_output_ms"] = round((time.monotonic() - clock) * 1000, 3)
    clock = time.monotonic()
    verification = backend.verify(source, staged, task.get("spec"))
    phase["verify_ms"] = round((time.monotonic() - clock) * 1000, 3)
    if isinstance(verification, dict) and (
        verification.get("ok") is False
        or verification.get("passed") is False
        or verification.get("valid") is False
    ):
        raise ValueError("Verification failed")
    return {
        "backend": MODULES[source.suffix.lower()],
        "metrics": metrics,
        "verification": verification,
        "phase_elapsed_ms": phase,
    }


def _publish_pages(source, output, force, folder, pages, pre_hashes=None):
    """Một trang giữ tên đã yêu cầu; nhiều trang thành TÊN-01.png, TÊN-02.png."""
    width = max(2, len(str(pages[-1][0])))
    targets = [
        (number, folder / name, output if len(pages) == 1 else output.with_name(f"{output.stem}-{number:0{width}}.png"))
        for number, name in pages
    ]
    # Kiểm mọi nguồn/đích và giữ bản phục hồi trước khi công bố trang đầu.
    snapshots = {}
    for index, (_, staged, target) in enumerate(targets):
        check_output(source, target, force, ".png")
        if not staged.is_file() or staged.stat().st_size == 0:
            raise ValueError("Missing or empty staged PNG page")
        old_hash = fingerprint(target) if target.exists() else None
        if pre_hashes is not None and old_hash != pre_hashes.get(target):
            raise ValueError("Destination changed during operation; output not published")
        saved = folder / f"rollback-{index}"
        if old_hash is not None:
            shutil.copy2(target, saved)
        snapshots[target] = (old_hash, saved)
    result = []
    published = []
    try:
        for number, staged, target in targets:
            check_output(source, target, force, ".png")
            if (fingerprint(target) if target.exists() else None) != snapshots[target][0]:
                raise ValueError("Destination changed during publication")
            backup = publish(staged, target, force)
            published.append((target, backup))
            result.append({"page": number, "output": str(target), "bytes": target.stat().st_size,
                           **({"backup": backup} if backup else {})})
    except BaseException as exc:
        recovery = []
        for target, backup in reversed(published):
            old_hash, saved = snapshots[target]
            try:
                if old_hash is None:
                    target.unlink(missing_ok=True)
                elif saved.exists():
                    os.replace(saved, target)
            except OSError:
                recovery.append(str(backup or saved))
                continue
            if backup:
                try:
                    Path(backup).unlink(missing_ok=True)
                except OSError:
                    pass
        if recovery:
            raise ValueError("Publication failed; rollback incomplete. Recovery copies: " + ", ".join(recovery)) from exc
        raise
    return result


def dispatch(args):
    started = time.monotonic()
    source_arg = Path(args.input).absolute()
    if source_arg.is_symlink():
        raise ValueError("Refusing symlink input")
    source = source_arg.resolve(strict=True)
    if not source.is_file():
        raise ValueError("Input must be a regular file")
    action = args.command
    spec = (
        validate_spec(read_json(args.spec), editing=action in {"edit", "benchmark"})
        if getattr(args, "spec", None)
        else None
    )
    if action == "edit" and spec is None:
        raise ValueError("An edit spec is required")
    if action == "recalculate" and source.suffix.lower() != ".xlsx":
        raise ValueError("recalculate supports XLSX only")
    if action in {"read", "compare"} and source.suffix.lower() not in MODULES:
        raise ValueError(f"{action} supports XLSX, DOCX and PPTX; use the doc-to-md skill for other formats")
    png = None
    if action == "render" and Path(args.output).suffix.lower() == ".png":
        png = _png_options(args)
    elif action == "render" and source.suffix.lower() == ".pdf":
        raise ValueError("A PDF input can only be rendered to .png")
    elif action == "render" and args.pages:
        raise ValueError("--pages applies to .png output only")
    report = None
    report_hash = None
    if action == "compare" and args.report:
        report = check_output(source, args.report, args.force, ".md")
        check_output(Path(args.against).resolve(strict=True), report, args.force, ".md")
        report_hash = fingerprint(report) if report.exists() else None
    output = None
    destination_hash = None
    pre_hashes = None
    if action in {"edit", "recalculate", "render"}:
        output = check_output(
            source,
            args.output,
            args.force,
            (".png" if png else ".pdf") if action == "render" else source.suffix.lower(),
        )
        if getattr(args, "spec", None):
            check_output(Path(args.spec).resolve(strict=True), output, args.force, output.suffix.lower())
        destination_hash = fingerprint(output) if output.exists() else None
        if png:
            prefix = output.stem + "-"
            pre_hashes = {output: destination_hash}
            for entry in output.parent.iterdir():
                if (
                    entry.name.startswith(prefix)
                    and entry.suffix.lower() == ".png"
                    and not entry.is_symlink()
                    and entry.is_file()
                ):
                    pre_hashes[entry] = fingerprint(entry)
    # Mọi backend chỉ nhận bản sao; nguồn gốc được băm lại trước khi công bố.
    original_hash = fingerprint(source)
    with tempfile.TemporaryDirectory(prefix=".office-", dir=output.parent if output else None) as temp:
        temp = Path(temp)
        copied = temp / ("source" + source.suffix.lower())
        shutil.copyfile(source, copied)
        copied.chmod(0o600)
        task = {
            "action": action,
            "source": str(copied),
            "spec": spec,
            "summary": getattr(args, "summary", False),
        }
        if png:
            folder = temp / "png"
            folder.mkdir(mode=0o700)
            task["png"] = {**png, "folder": str(folder)}
        if action == "compare":
            against = Path(args.against).resolve(strict=True)
            if against.suffix.lower() != source.suffix.lower():
                raise ValueError("compare needs two files of the same format")
            shutil.copyfile(against, temp / ("original" + against.suffix.lower()))
            task["original"] = str(temp / ("original" + against.suffix.lower()))
            task["compare"] = {"styles": args.styles, "limit": args.limit, "by_position": args.by_position}
        if action == "read":
            task["read"] = {
                "layout": args.layout,
                "sheets": args.sheet,
                "range": args.range,
                "find": args.find,
                "styles": args.styles,
                "limit": args.limit,
            }
        if getattr(args, "source", None):
            original = Path(args.source).resolve(strict=True)
            if original.suffix.lower() != source.suffix.lower():
                raise ValueError("Verification source format must match input")
            comparison = temp / ("original" + original.suffix.lower())
            shutil.copyfile(original, comparison)
            task["original"] = str(comparison)
        if output:
            task["staged"] = str(temp / ("result" + output.suffix.lower()))
        request = temp / "task.json"
        request.write_text(json.dumps(task), encoding="utf-8")
        request.chmod(0o600)
        command, _ = cap(
            [sys.executable, "-P", str(ROOT / "office.py"), "_worker", str(request)], worker_limit()
        )
        raw = run_process(command, args.timeout)
        result = json.loads(raw)
        if fingerprint(source) != original_hash:
            raise ValueError("Input changed during operation; output not published")
        if report:
            from .compare import markdown_report
            staged_report = temp / "report.md"
            staged_report.write_text(markdown_report(result, args.lang), encoding="utf-8")
            check_output(source, report, args.force, ".md")
            if (fingerprint(report) if report.exists() else None) != report_hash:
                raise ValueError("Destination changed during operation; report not published")
            backup = publish(staged_report, report, args.force)
            result["report"] = str(report)
            if backup:
                result["report_backup"] = str(backup)
        if png:
            result["pages"] = _publish_pages(
                source, output, args.force, Path(task["png"]["folder"]), result["pages"], pre_hashes
            )
        elif output:
            # Kiểm tra lại ngay trước bước công bố để chặn file xuất hiện giữa chừng.
            check_output(source, output, args.force, output.suffix.lower())
            if (fingerprint(output) if output.exists() else None) != destination_hash:
                raise ValueError("Destination changed during operation; output not published")
            backup = publish(Path(task["staged"]), output, args.force)
            result.update(output=str(output), bytes=output.stat().st_size, sha256=fingerprint(output))
            if backup:
                result["backup"] = backup
        result.update(
            command=action,
            total_elapsed_ms=round((time.monotonic() - started) * 1000, 3),
            source_sha256=original_hash,
        )
        return result
