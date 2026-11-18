param(
    [string]$DocxPath = "",
    [string]$PdfPath = ""
)

$projectRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($DocxPath)) {
    $DocxPath = Join-Path $projectRoot "docs\output\Руководство_и_шаблон_ВКР.docx"
}
if (-not (Test-Path $DocxPath)) {
    Write-Error "File not found: $DocxPath"
    exit 1
}
$DocxPath = (Resolve-Path $DocxPath).Path

$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$job = Start-Job -ArgumentList $DocxPath, $PdfPath -ScriptBlock {
    param($docFile, $pdfFile)
    $word = $null
    $doc = $null
    try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $word.AutomationSecurity = 3
        $doc = $word.Documents.Open($docFile)
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) {
            $toc.Update()
        }
        $doc.Fields.Update() | Out-Null
        foreach ($sec in $doc.Sections) {
            foreach ($hdr in $sec.Headers) { $hdr.Range.Fields.Update() | Out-Null }
            foreach ($ftr in $sec.Footers) { $ftr.Range.Fields.Update() | Out-Null }
        }
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) {
            $toc.UpdatePageNumbers()
        }
        $pages = $doc.ComputeStatistics(2)
        $tocs = $doc.TablesOfContents.Count
        $quickCount = 0
        foreach ($st in $doc.Styles) {
            if ($st.QuickStyle) { $quickCount++ }
        }
        $doc.Save()
        if (-not [string]::IsNullOrWhiteSpace($pdfFile)) {
            $doc.ExportAsFixedFormat($pdfFile, 17)
        }
        Write-Output "OK pages=$pages tocs=$tocs quick_count=$quickCount"
    } finally {
        if ($doc -ne $null) { try { $doc.Close([ref]$false) } catch {} }
        if ($word -ne $null) { try { if ($word.Documents.Count -eq 0) { $word.Quit([ref]$false) } } catch {} }
    }
}

$done = Wait-Job $job -Timeout 90
if ($done) {
    Receive-Job $job
} else {
    Write-Output "TIMEOUT"
    Stop-Job $job
    $after = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    foreach ($p in $after) {
        if ($before -notcontains $p) { Stop-Process -Id $p -Force -ErrorAction SilentlyContinue }
    }
}
Remove-Job $job -Force -ErrorAction SilentlyContinue
