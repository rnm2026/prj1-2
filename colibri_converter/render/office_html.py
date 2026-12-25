"""Мост Windows COM (Word -> Filtered HTML -> Excel .xlsx) через PowerShell.

Запускается ТОЛЬКО когда пользователь явно включил опцию «Через HTML».
Не требует дополнительных Python-пакетов (pywin32 не нужен): использует
встроенный powershell.exe с передачей путей через переменные окружения
(без подстановки имён файлов в код скрипта) и принудительно отключает
выполнение макросов (AutomationSecurity = 3).
"""

from __future__ import annotations

import logging
import os
import shutil
import subprocess
from pathlib import Path

log = logging.getLogger("colibri_converter.render.office_html")

_PS_WORD_TO_HTML = r"""
$ErrorActionPreference = 'Stop'
$src = $env:COLIBRI_SRC
$dst = $env:COLIBRI_DST
$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    # msoAutomationSecurityForceDisable = 3 (запрет любых макросов)
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Open($src, $false, $true)
    # wdFormatFilteredHTML = 10
    $doc.SaveAs([ref]$dst, [ref]10)
} finally {
    if ($null -ne $doc) {
        $doc.Close([ref]$false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
    }
    if ($null -ne $word) {
        $word.Quit([ref]$false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""

_PS_HTML_TO_XLSX = r"""
$ErrorActionPreference = 'Stop'
$src = $env:COLIBRI_SRC
$dst = $env:COLIBRI_DST
$excel = $null
$wb = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AutomationSecurity = 3
    $wb = $excel.Workbooks.Open($src, 0, $true)
    # xlOpenXMLWorkbook = 51 (.xlsx)
    $wb.SaveAs($dst, 51)
} finally {
    if ($null -ne $wb) {
        $wb.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
    }
    if ($null -ne $excel) {
        $excel.Quit()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
"""


def _powershell_exe() -> str | None:
    if os.name != "nt":
        return None
    return shutil.which("powershell.exe") or shutil.which("powershell")


def _run_ps(script: str, src: Path, dst: Path, timeout: int) -> bool:
    ps = _powershell_exe()
    if not ps:
        return False
    env = os.environ.copy()
    env["COLIBRI_SRC"] = str(src.resolve())
    env["COLIBRI_DST"] = str(dst.resolve())
    try:
        proc = subprocess.run(
            [ps, "-NoProfile", "-NonInteractive", "-Command", script],
            env=env,
            capture_output=True,
            text=True,
            timeout=timeout,
            check=False,
        )
        if proc.returncode != 0:
            log.debug("COM PowerShell error (%s): %s", proc.returncode, proc.stderr[-300:])
            return False
        return dst.is_file() and dst.stat().st_size > 0
    except (OSError, subprocess.TimeoutExpired) as exc:
        log.debug("COM PowerShell unavailable/failed: %s", exc)
        return False


def word_docx_to_html(src_docx: Path, dst_html: Path, *, timeout: int = 120) -> bool:
    """Пробует сохранить .docx как Filtered HTML через установленный MS Word."""
    return _run_ps(_PS_WORD_TO_HTML, src_docx, dst_html, timeout)


def excel_html_to_xlsx(src_html: Path, dst_xlsx: Path, *, timeout: int = 120) -> bool:
    """Пробует открыть .html и пересохранить как .xlsx через установленный MS Excel."""
    return _run_ps(_PS_HTML_TO_XLSX, src_html, dst_xlsx, timeout)
