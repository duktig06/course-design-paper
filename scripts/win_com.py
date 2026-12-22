"""Optional Windows Word / WPS COM PDF export backend (Tier 3 fallback when LibreOffice is absent).
Uses pywin32 when installed, otherwise falls back to built-in Windows PowerShell COM automation.
Safe to import on macOS / Linux (returns unavailable cleanly)."""
from __future__ import annotations

import os
from pathlib import Path
import shutil
import subprocess


def find_win_office_com() -> str | None:
    """Detect whether Word or WPS COM automation is available on Windows."""
    if os.name != 'nt':
        return None
    override = os.environ.get('CDP_WIN_COM', '').strip().lower()
    if override in ('0', 'false', 'off', 'none'):
        return None
    try:
        import winreg
        for prog_id, label in (
            ('Word.Application', 'Word-COM'),
            ('KWPS.Application', 'WPS-COM'),
            ('Kwps.Application', 'WPS-COM'),
        ):
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
                    return label
            except OSError:
                continue
    except Exception:
        pass
    return None


def _export_via_pywin32(src: Path, dst: Path) -> str | None:
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        return None
    pythoncom.CoInitialize()
    try:
        for prog_id, label in (
            ('Word.Application', 'Word-COM'),
            ('KWPS.Application', 'WPS-COM'),
            ('Kwps.Application', 'WPS-COM'),
        ):
            app = None
            doc = None
            try:
                app = win32com.client.DispatchEx(prog_id)
                app.Visible = False
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass
                doc = app.Documents.Open(str(src.resolve()), ReadOnly=True)
                try:
                    doc.Fields.Update()
                    for toc in doc.TablesOfContents:
                        toc.Update()
                except Exception:
                    pass
                # 17 = wdExportFormatPDF
                doc.ExportAsFixedFormat(str(dst.resolve()), 17)
                if dst.is_file():
                    return label
            except Exception:
                continue
            finally:
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
                if app is not None:
                    try:
                        app.Quit()
                    except Exception:
                        pass
    finally:
        pythoncom.CoUninitialize()
    return None


def _export_via_powershell(src: Path, dst: Path, timeout: int = 120) -> str:
    ps = shutil.which('powershell') or shutil.which('pwsh')
    if not ps:
        raise RuntimeError('未找到 PowerShell，无法调用 Word/WPS COM 导出 PDF')
    src_s = str(src.resolve()).replace("'", "''")
    dst_s = str(dst.resolve()).replace("'", "''")
    script = (
        "$ErrorActionPreference = 'Stop'\n"
        "$progIds = @('Word.Application', 'KWPS.Application', 'Kwps.Application')\n"
        "$used = $null\n"
        "foreach ($pid in $progIds) {\n"
        "  $app = $null; $doc = $null\n"
        "  try {\n"
        "    $app = New-Object -ComObject $pid\n"
        "    $app.Visible = $false\n"
        "    try { $app.DisplayAlerts = 0 } catch {}\n"
        f"    $doc = $app.Documents.Open('{src_s}', $false, $true)\n"
        "    try { $doc.Fields.Update() | Out-Null } catch {}\n"
        "    try { foreach ($t in $doc.TablesOfContents) { $t.Update() } } catch {}\n"
        f"    $doc.ExportAsFixedFormat('{dst_s}', 17)\n"
        "    $used = $pid; break\n"
        "  } catch {\n"
        "  } finally {\n"
        "    if ($doc) { try { $doc.Close($false) } catch {} }\n"
        "    if ($app) { try { $app.Quit() } catch {} }\n"
        "  }\n"
        "}\n"
        "if (-not $used) { throw 'No Word/WPS COM server succeeded' }\n"
        "Write-Output $used\n"
    )
    res = subprocess.run(
        [ps, '-NoProfile', '-NonInteractive', '-Command', script],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding='utf-8',
        errors='replace',
        timeout=timeout,
    )
    if res.returncode != 0 or not dst.is_file():
        raise RuntimeError(f'Word/WPS COM 导出 PDF 失败: {(res.stderr or res.stdout).strip()[:300]}')
    out = res.stdout.strip()
    return 'Word-COM' if 'Word' in out else 'WPS-COM'


def export_pdf_com(src_docx: Path, dst_pdf: Path, timeout: int = 120) -> str:
    """Export a DOCX to PDF on Windows via Word or WPS COM, returning the backend name."""
    if os.name != 'nt':
        raise RuntimeError('Word/WPS COM 后端仅支持 Windows 系统')
    label = _export_via_pywin32(src_docx, dst_pdf)
    if label:
        return label
    return _export_via_powershell(src_docx, dst_pdf, timeout=timeout)
