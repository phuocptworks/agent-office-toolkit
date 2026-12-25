#!/usr/bin/env python3
"""Linux-only phase measurement with a verified systemd user memory cap."""
import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
import time
import uuid


def child(output, limit, command):
    rel = next(line[3:] for line in Path('/proc/self/cgroup').read_text().splitlines() if line.startswith('0::'))
    group = Path('/sys/fs/cgroup') / rel.lstrip('/')
    actual = int((group/'memory.max').read_text())
    swap = int((group/'memory.swap.max').read_text())
    if actual != limit or swap != 0:
        raise RuntimeError(f'Unexpected memory limits: {actual}, swap {swap}')
    timer = Path(output).with_suffix('.time')
    started = time.monotonic()
    p = subprocess.run(['/usr/bin/time', '-f', '%e %M', '-o', str(timer), '--', *command])
    timing = timer.read_text().splitlines()[-1].split()
    data = dict(returncode=p.returncode, elapsed_seconds=round(time.monotonic()-started, 6),
                process_seconds=float(timing[0]), peak_rss_bytes=int(timing[1])*1024,
                peak_cgroup_bytes=int((group/'memory.peak').read_text()), memory_max_bytes=actual,
                swap_max_bytes=swap, memory_events=dict(line.split() for line in (group/'memory.events').read_text().splitlines()))
    Path(output).write_text(json.dumps(data, indent=2)+'\n')
    return p.returncode


def run(directory, command, memory_mib=2048, timeout=120, *, cwd=None):
    directory = Path(directory).resolve()
    directory.mkdir(parents=True, exist_ok=True)
    output = directory/'measurement.json'
    if output.exists():
        raise ValueError(f'Existing measurement: {output}; choose a new directory')
    unit = 'office-bench-' + uuid.uuid4().hex
    limit = memory_mib * 1024**2
    env = dict(os.environ, XDG_RUNTIME_DIR=f'/run/user/{os.getuid()}',
               DBUS_SESSION_BUS_ADDRESS=f'unix:path=/run/user/{os.getuid()}/bus')
    # systemd user services do not inherit the client's environment. Explicitly
    # carry PATH (runtime lookup) and optional toolkit overrides, no secrets.
    command_env = ['--setenv=PATH='+env.get('PATH','/usr/bin:/bin')]
    for k in ['OFFICE_NODE','OFFICE_CARGO','OFFICE_NPM','OFFICE_SOFFICE',
              'OFFICE_PYTHON','OFFICE_USE_SYSTEM_PYTHON','OFFICE_UNO_PYTHON']:
        if k in env: command_env.append('--setenv='+k+'='+env[k])
    args = ['systemd-run','--user','--quiet','--wait','--pipe','--collect','--unit='+unit,
            '-p',f'MemoryMax={limit}','-p','MemorySwapMax=0','-p','MemoryAccounting=yes',
            '-p',f'RuntimeMaxSec={timeout}', '--working-directory='+str(Path(cwd).resolve() if cwd else directory),
            *command_env, sys.executable, '-P', str(Path(__file__).resolve()),
            '--child', str(output), '--limit', str(limit), '--', *command]
    started = time.monotonic()
    try:
        p = subprocess.run(args, env=env, capture_output=True, text=True, timeout=timeout+30)
    except subprocess.TimeoutExpired:
        subprocess.run(['systemctl','--user','stop',unit], env=env, capture_output=True)
        raise
    (directory/'stdout.log').write_text(p.stdout)
    (directory/'stderr.log').write_text(p.stderr)
    data = json.loads(output.read_text()) if output.exists() else {}
    data.update(command=command, launcher_returncode=p.returncode, wall_seconds=round(time.monotonic()-started, 6), unit=unit)
    data['pass_memory'] = (p.returncode == 0 and data.get('returncode') == 0 and
        data.get('memory_max_bytes') == limit and data.get('swap_max_bytes') == 0 and
        0 < data.get('peak_cgroup_bytes',limit) < limit and data.get('memory_events',{}).get('oom_kill') == '0')
    output.write_text(json.dumps(data, indent=2)+'\n')
    return data


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--out')
    parser.add_argument('--memory-mib', type=int, default=2048)
    parser.add_argument('--timeout', type=int, default=120)
    parser.add_argument('--child')
    parser.add_argument('--limit', type=int)
    parser.add_argument('command', nargs=argparse.REMAINDER)
    a = parser.parse_args()
    command = a.command[1:] if a.command[:1] == ['--'] else a.command
    if not command: parser.error('command required after --')
    if a.child:
        sys.exit(child(a.child, a.limit, command))
    if not a.out or a.memory_mib <= 0 or a.timeout <= 0: parser.error('positive limits and --out required')
    result = run(a.out, command, a.memory_mib, a.timeout)
    print(json.dumps(result))
    sys.exit(0 if result['pass_memory'] else 1)
