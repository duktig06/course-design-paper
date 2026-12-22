"""Reviewed local command runner that captures verifiable coursework execution evidence.
Executes a user/agent-reviewed command in an optional isolated working copy, records
cmd, exit_code, duration, stdout, stderr, SHA-256 digests, and writes run-evidence.json."""
from __future__ import annotations

import argparse
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time

from diagnostics import configure_utf8_stdio, emit_error

SENSITIVE_RE = re.compile(
    r'((?:api[_-]?key|token|secret|password|passwd)\s*[:=]\s*[^\s,;]+|/Users/[^\s"\'<>]+|[A-Za-z]:\\Users\\[^\s"\'<>]+|/home/[^\s"\'<>]+)',
    re.I,
)


def _redact(text: str) -> str:
    return SENSITIVE_RE.sub('[REDACTED]', text)


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def run_command_evidence(
    cmd: list[str],
    *,
    cwd: Path | None = None,
    output_path: Path,
    timeout: int = 120,
    copy_work: bool = False,
    artifacts: list[str] | None = None,
    redact: bool = True,
    overwrite: bool = False,
) -> dict:
    if not cmd:
        raise ValueError('必须提供要执行的命令参数')
    output_path = Path(output_path).resolve()
    if output_path.exists() and not overwrite:
        raise FileExistsError(f'证据文件已存在: {output_path}（可传入 --overwrite 覆盖）')
    src_cwd = Path(cwd).resolve() if cwd else Path.cwd().resolve()
    if not src_cwd.is_dir():
        raise FileNotFoundError(f'工作目录不存在: {src_cwd}')

    tmp_ctx = tempfile.TemporaryDirectory(prefix='cdp_runner_') if copy_work else None
    try:
        exec_cwd = src_cwd
        if tmp_ctx is not None:
            exec_cwd = Path(tmp_ctx.name) / 'work'
            shutil.copytree(
                src_cwd,
                exec_cwd,
                ignore=shutil.ignore_patterns('.git', '.venv', 'node_modules', '__pycache__', '*.pyc'),
            )
        env = os.environ.copy()
        env['PYTHONUTF8'] = '1'
        env['PYTHONDONTWRITEBYTECODE'] = '1'
        started = time.monotonic()
        proc = subprocess.run(
            cmd,
            cwd=str(exec_cwd),
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
            errors='replace',
            timeout=timeout,
            env=env,
        )
        duration = round(time.monotonic() - started, 3)

        raw_stdout = proc.stdout or ''
        raw_stderr = proc.stderr or ''
        out_sha = _sha256_bytes(raw_stdout.encode('utf-8'))
        err_sha = _sha256_bytes(raw_stderr.encode('utf-8'))

        recorded_artifacts = []
        for rel in (artifacts or []):
            cand = (exec_cwd / rel).resolve()
            if not cand.is_relative_to(exec_cwd) or not cand.is_file():
                recorded_artifacts.append({'path': rel, 'exists': False, 'sha256': None, 'size': 0})
            else:
                data = cand.read_bytes()
                recorded_artifacts.append({
                    'path': rel,
                    'exists': True,
                    'sha256': _sha256_bytes(data),
                    'size': len(data),
                })

        record = {
            'ok': proc.returncode == 0,
            'timestamp_utc': datetime.now(timezone.utc).isoformat(),
            'cmd': cmd,
            'isolated_copy': copy_work,
            'exit_code': proc.returncode,
            'duration_sec': duration,
            'stdout_sha256': out_sha,
            'stderr_sha256': err_sha,
            'stdout': _redact(raw_stdout) if redact else raw_stdout,
            'stderr': _redact(raw_stderr) if redact else raw_stderr,
            'artifacts': recorded_artifacts,
            'claim_template': {
                'text': '【待替换：正文实测结论句】',
                'basis': 'run',
                'input': ' '.join(cmd),
                'output': (_redact(raw_stdout) if redact else raw_stdout).strip().splitlines()[-1][:120] if raw_stdout.strip() else f'exit_code={proc.returncode}',
                'evidence': output_path.name,
            },
        }
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(json.dumps(record, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
        return record
    finally:
        if tmp_ctx is not None:
            tmp_ctx.cleanup()


def main() -> int:
    configure_utf8_stdio()
    ap = argparse.ArgumentParser(
        description='Execute a reviewed coursework command and emit verifiable run-evidence.json.'
    )
    ap.add_argument('--cwd', type=Path, help='Project working directory (default: current directory)')
    ap.add_argument('--out', type=Path, default=Path('run-evidence.json'), help='Output evidence JSON path')
    ap.add_argument('--timeout', type=int, default=120, help='Command timeout in seconds (default: 120)')
    ap.add_argument('--copy-work', action='store_true', help='Run inside a temporary copy of --cwd (never mutates source)')
    ap.add_argument('--artifact', action='append', default=[], help='Relative artifact path to hash and record (repeatable)')
    ap.add_argument('--no-redact', action='store_true', help='Disable automatic path/secret redaction in saved logs')
    ap.add_argument('--overwrite', action='store_true', help='Overwrite --out if it exists')
    ap.add_argument('command', nargs=argparse.REMAINDER, help='Command to run (prefix with --)')
    args = ap.parse_args()
    cmd = list(args.command)
    if cmd and cmd[0] == '--':
        cmd = cmd[1:]
    if not cmd:
        return emit_error(
            '缺少待执行命令，请使用 `-- <命令> [参数...]` 传入',
            code='MISSING_COMMAND',
            location='runner',
            fix_hint='例如: python scripts/run.py exec --cwd ./project --out run-evidence.json -- pytest -q',
            exit_code=2,
        )
    try:
        res = run_command_evidence(
            cmd,
            cwd=args.cwd,
            output_path=args.out,
            timeout=args.timeout,
            copy_work=args.copy_work,
            artifacts=args.artifact,
            redact=not args.no_redact,
            overwrite=args.overwrite,
        )
    except Exception as exc:
        return emit_error(str(exc), code='RUNNER_ERROR', location='runner', fix_hint='检查命令、工作目录与超时设置')
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res['ok'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
