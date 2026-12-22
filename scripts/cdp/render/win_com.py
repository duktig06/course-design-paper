"""Optional Windows Word / WPS COM PDF export backend (Tier 3 fallback when LibreOffice is absent).
Uses pywin32 when installed, otherwise falls back to built-in Windows PowerShell COM automation.
Safe to import on macOS / Linux (returns unavailable cleanly)."""
from __future__ import annotations

import os
import shutil
import subprocess
from pathlib import Path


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


class WinOfficeSession:
    """Reusable hidden Word/WPS COM session across multiple render passes (with guaranteed cleanup)."""

    def __init__(self) -> None:
        self._app = None
        self._label: str | None = None
        self._coinit = False

    def __enter__(self) -> 'WinOfficeSession':
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.close()

    def _ensure_app(self) -> tuple[object | None, str | None]:
        if self._app is not None:
            return self._app, self._label
        if os.name != 'nt':
            return None, None
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except ImportError:
            return None, None
        if not self._coinit:
            pythoncom.CoInitialize()
            self._coinit = True
        for prog_id, label in (
            ('Word.Application', 'Word-COM'),
            ('KWPS.Application', 'WPS-COM'),
            ('Kwps.Application', 'WPS-COM'),
        ):
            try:
                app = win32com.client.DispatchEx(prog_id)
                app.Visible = False
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass
                self._app = app
                self._label = label
                return app, label
            except Exception:
                continue
        return None, None

    def export_pdf(self, src: Path, dst: Path, timeout: int = 120) -> str:
        app, label = self._ensure_app()
        if app is not None and label is not None:
            doc = None
            try:
                doc = app.Documents.Open(str(src.resolve()), ReadOnly=True)
                try:
                    doc.Fields.Update()
                    for toc in doc.TablesOfContents:
                        toc.Update()
                except Exception:
                    pass
                doc.ExportAsFixedFormat(str(dst.resolve()), 17)
                if dst.is_file():
                    return label
            finally:
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
        return _export_via_powershell(src, dst, timeout=timeout)

    def convert_doc_to_docx(self, src: Path, dst: Path, timeout: int = 120) -> str:
        """Convert legacy .doc to .docx on Windows via Word/WPS COM."""
        app, label = self._ensure_app()
        if app is not None and label is not None:
            doc = None
            try:
                doc = app.Documents.Open(str(src.resolve()), ReadOnly=True)
                # 16 = wdFormatDocumentDefault (.docx)
                doc.SaveAs2(str(dst.resolve()), FileFormat=16)
                if dst.is_file():
                    return label
            finally:
                if doc is not None:
                    try:
                        doc.Close(False)
                    except Exception:
                        pass
        return _convert_doc_via_powershell(src, dst, timeout=timeout)

    def close(self) -> None:
        if self._app is not None:
            try:
                self._app.Quit()
            except Exception:
                pass
            self._app = None
            self._label = None
        if self._coinit:
            try:
                import pythoncom  # type: ignore
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._coinit = False


def _export_via_pywin32(src: Path, dst: Path) -> str | None:
    with WinOfficeSession() as sess:
        app, label = sess._ensure_app()
        if app is None or label is None:
            return None
        return sess.export_pdf(src, dst)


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


def _convert_doc_via_powershell(src: Path, dst: Path, timeout: int = 120) -> str:
    ps = shutil.which('powershell') or shutil.which('pwsh')
    if not ps:
        raise RuntimeError('未找到 PowerShell，无法调用 Word/WPS COM 转换 .doc')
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
        f"    $doc.SaveAs2('{dst_s}', 16)\n"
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
        raise RuntimeError(f'Word/WPS COM 转换 .doc 失败: {(res.stderr or res.stdout).strip()[:300]}')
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


def convert_doc_com(src_doc: Path, dst_docx: Path, timeout: int = 120) -> str:
    """Convert a legacy .doc file to .docx on Windows via Word or WPS COM."""
    if os.name != 'nt':
        raise RuntimeError('Word/WPS COM 后端仅支持 Windows 系统')
    with WinOfficeSession() as sess:
        return sess.convert_doc_to_docx(src_doc, dst_docx, timeout=timeout)


__all__ = ['WinOfficeSession', 'convert_doc_com', 'export_pdf_com', 'find_win_office_com']
