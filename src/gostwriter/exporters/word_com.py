"""Автоматизация Microsoft Word (Windows COM) для обновления полей TOC/PAGE, экспорта PDF и проверки .dotx."""

from __future__ import annotations

import subprocess
from pathlib import Path


def _ps_escape(val: str) -> str:
    return val.replace("'", "''")


def update_and_export_pdf(
    docx_path: str | Path,
    pdf_path: str | Path | None = None,
    *,
    timeout_sec: int = 90,
) -> str:
    """Обновить оглавление/поля в .docx через Microsoft Word и опционально экспортировать в PDF."""
    doc_abs = str(Path(docx_path).resolve())
    pdf_abs = str(Path(pdf_path).resolve()) if pdf_path else ""

    ps_script = f"""
$ErrorActionPreference = 'Stop'
$docFile = '{_ps_escape(doc_abs)}'
$pdfFile = '{_ps_escape(pdf_abs)}'
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Open($docFile)
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) {{ $toc.Update() }}
    $doc.Fields.Update() | Out-Null
    foreach ($sec in $doc.Sections) {{
        foreach ($hdr in $sec.Headers) {{ $hdr.Range.Fields.Update() | Out-Null }}
        foreach ($ftr in $sec.Footers) {{ $ftr.Range.Fields.Update() | Out-Null }}
    }}
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) {{ $toc.UpdatePageNumbers() }}
    $pages = $doc.ComputeStatistics(2)
    $tocs = $doc.TablesOfContents.Count
    $quickCount = 0
    foreach ($st in $doc.Styles) {{ if ($st.QuickStyle) {{ $quickCount++ }} }}
    $doc.Save()
    if (-not [string]::IsNullOrWhiteSpace($pdfFile)) {{
        $doc.ExportAsFixedFormat($pdfFile, 17)
    }}
    Write-Output "OK pages=$pages tocs=$tocs quick_count=$quickCount"
}} finally {{
    if ($doc -ne $null) {{ try {{ $doc.Close([ref]$false) }} catch {{}} }}
    if ($word -ne $null) {{ try {{ if ($word.Documents.Count -eq 0) {{ $word.Quit([ref]$false) }} }} catch {{}} }}
}}
"""
    res = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout_sec,
        check=True,
    )
    return res.stdout.strip()


def verify_dotx_with_word(dotx_path: str | Path, *, timeout_sec: int = 60) -> str:
    """Проверить открытие .dotx и создание нового документа на его базе через MS Word COM."""
    tmpl_abs = str(Path(dotx_path).resolve())
    ps_script = f"""
$ErrorActionPreference = 'Stop'
$tmplFile = '{_ps_escape(tmpl_abs)}'
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $doc = $word.Documents.Add($tmplFile)
    $pages = $doc.ComputeStatistics(2)
    $quickCount = 0
    foreach ($st in $doc.Styles) {{ if ($st.QuickStyle) {{ $quickCount++ }} }}
    $sec = $doc.Sections.Item(1)
    $topMm = [math]::Round($word.PointsToMillimeters($sec.PageSetup.TopMargin), 1)
    $botMm = [math]::Round($word.PointsToMillimeters($sec.PageSetup.BottomMargin), 1)
    $leftMm = [math]::Round($word.PointsToMillimeters($sec.PageSetup.LeftMargin), 1)
    $rightMm = [math]::Round($word.PointsToMillimeters($sec.PageSetup.RightMargin), 1)
    Write-Output "OK pages=$pages quick_count=$quickCount margins=($topMm,$botMm,$leftMm,$rightMm)"
}} finally {{
    if ($doc -ne $null) {{ try {{ $doc.Close([ref]$false) }} catch {{}} }}
    if ($word -ne $null) {{ try {{ if ($word.Documents.Count -eq 0) {{ $word.Quit([ref]$false) }} }} catch {{}} }}
}}
"""
    res = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout_sec,
        check=True,
    )
    return res.stdout.strip()
