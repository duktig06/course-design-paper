"""Unified structured JSON diagnostics for all course-design-paper CLI entrypoints."""
from __future__ import annotations

import json
import sys
from typing import Any


def make_diagnostic(
    *,
    ok: bool = False,
    code: str = "CLI_ERROR",
    severity: str = "error",
    location: str = "cli",
    message: str = "",
    fix_hint: str = "",
    extra: dict[str, Any] | None = None,
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "ok": ok,
        "code": code,
        "severity": severity,
        "location": location,
        "message": message,
        "fix_hint": fix_hint,
    }
    if extra:
        payload.update(extra)
    return payload


def emit_error(
    message: str,
    *,
    code: str = "CLI_ERROR",
    location: str = "cli",
    fix_hint: str = "",
    severity: str = "error",
    extra: dict[str, Any] | None = None,
    exit_code: int = 1,
) -> int:
    diag = make_diagnostic(
        ok=False,
        code=code,
        severity=severity,
        location=location,
        message=message,
        fix_hint=fix_hint,
        extra=extra,
    )
    print(json.dumps(diag, ensure_ascii=False, indent=2))
    return exit_code


def configure_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
