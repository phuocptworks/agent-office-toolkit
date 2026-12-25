"""Trần RAM cho tiến trình con, để một lệnh lỗi không làm đứng cả máy."""

import os
from pathlib import Path
import re
import shutil
import subprocess
import sys

WORKER_DEFAULT = "4G"
OOM_CODES = (137, -9, 143, -15)


def parse_size(text):
    """'2G' / '512M' thành byte; 'off' thành None."""
    value = str(text).strip()
    if value.lower() == "off":
        return None
    match = re.fullmatch(r"([1-9][0-9]{0,5})([MG])", value.upper())
    if not match:
        raise ValueError("Memory limit must look like 512M or 2G")
    size = int(match[1]) * 1024 ** (2 if match[2] == "M" else 3)
    if size < 64 * 1024**2:
        raise ValueError("Memory limit must be at least 64M")
    return size


def already_capped(limit):
    """True khi cgroup hiện tại hoặc cgroup cha đã có trần không lớn hơn limit."""
    try:
        line = next(x for x in Path("/proc/self/cgroup").read_text().splitlines() if x.startswith("0::"))
        root = Path("/sys/fs/cgroup")
        group = root / line[3:].lstrip("/")
        while group != root and root in group.parents:
            try:
                value = (group / "memory.max").read_text().strip()
            except OSError:
                value = "max"
            if value != "max" and int(value) <= limit:
                return True
            group = group.parent
    except (OSError, StopIteration, ValueError):
        pass
    return False


def _scope(limit):
    return [
        "systemd-run", "--user", "--scope", "--quiet", "--collect",
        "-p", f"MemoryMax={limit}", "-p", "MemorySwapMax=0", "-p", "OOMPolicy=continue", "--",
    ]  # fmt: skip


def cap(command, limit):
    """Trả (command, kiểu trần): cgroup, inherited, address-space hoặc None.

    systemd-run --scope exec ngay trong tiến trình gọi nên giữ PID, process
    group, stdin và exit code; timeout của caller vẫn dừng được cả cây.
    """
    if limit is None:
        return list(command), None
    if sys.platform.startswith("linux"):
        if already_capped(limit):
            return list(command), "inherited"
        if shutil.which("systemd-run"):
            try:
                probe = subprocess.run([*_scope(limit), "true"], capture_output=True, timeout=10)
                if probe.returncode == 0:
                    return [*_scope(limit), *command], "cgroup"
            except (OSError, subprocess.SubprocessError):
                pass
        if shutil.which("prlimit"):
            # Trần theo từng tiến trình, yếu hơn cgroup nhưng vẫn chặn cấp phát vô hạn.
            return ["prlimit", f"--as={limit}", "--", *command], "address-space"
    return list(command), None


def worker_limit():
    return parse_size(os.environ.get("OFFICE_MEMORY_MAX") or WORKER_DEFAULT)
