param([string]$Src, [string]$Pdf)
$ErrorActionPreference = 'Stop'
$ext = [System.IO.Path]::GetExtension($Src).ToLowerInvariant()
$app = $null
$doc = $null
$wb = $null
try {
    $pdfDir = Split-Path -Parent $Pdf
    if ($pdfDir -and -not (Test-Path $pdfDir)) { New-Item -ItemType Directory -Path $pdfDir -Force | Out-Null }
    if (Test-Path $Pdf) { Remove-Item $Pdf -Force -ErrorAction SilentlyContinue }
    if ($ext -eq '.docx' -or $ext -eq '.doc') {
        $app = New-Object -ComObject Word.Application
        $app.Visible = $false
        $app.DisplayAlerts = 0
        $doc = $app.Documents.Open($Src, $false, $true)
        $doc.ExportAsFixedFormat($Pdf, 17)
        $doc.Close($false)
        $doc = $null
        $app.Quit()
        $app = $null
    } elseif ($ext -eq '.xlsx' -or $ext -eq '.xls') {
        $app = New-Object -ComObject Excel.Application
        $app.Visible = $false
        $app.DisplayAlerts = $false
        $app.AutomationSecurity = 3
        $wb = $app.Workbooks.Open($Src, 0, $true)
        $ws = $null
        $count = $wb.Worksheets.Count
        for ($i = 1; $i -le $count; $i++) {
            $sheet = $wb.Worksheets.Item($i)
            try {
                $ur = $sheet.UsedRange
                if ($ur -and $ur.Cells.Count -gt 1) { $ws = $sheet; break }
            } catch { }
        }
        if (-not $ws) { $ws = $wb.Worksheets.Item(1) }
        $ws.ExportAsFixedFormat(0, $Pdf)
        $wb.Close($false)
        $wb = $null
        $app.Quit()
        $app = $null
    } else {
        throw "Unsupported file type: $ext"
    }
    Write-Output 'OK'
} catch {
    Write-Output ('ERR: ' + $_.Exception.Message)
    exit 1
} finally {
    if ($doc) { try { $doc.Close($false) } catch { } }
    if ($wb) { try { $wb.Close($false) } catch { } }
    if ($app) { try { $app.Quit() } catch { } }
}
