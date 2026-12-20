param([string]$Src, [string]$Dst, [string]$Kind)
$ErrorActionPreference = 'Stop'
$app = $null
$wb = $null
$doc = $null
$pres = $null
try {
    if ($Kind -eq 'excel') {
        $app = New-Object -ComObject Excel.Application
        $app.Visible = $false
        $app.DisplayAlerts = $false
        $app.AutomationSecurity = 3
        $wb = $app.Workbooks.Open($Src, 0, $true)
        $wb.SaveAs($Dst, 51)
        $wb.Close($false)
        $app.Quit()
    } elseif ($Kind -eq 'word') {
        $app = New-Object -ComObject Word.Application
        $app.Visible = $false
        $app.DisplayAlerts = 0
        $doc = $app.Documents.Open($Src, $false, $true)
        $doc.SaveAs2($Dst, 16)
        $doc.Close($false)
        $app.Quit()
    } elseif ($Kind -eq 'powerpoint') {
        $app = New-Object -ComObject PowerPoint.Application
        $pres = $app.Presentations.Open($Src, -1, 0, 0)
        $pres.SaveAs($Dst, 24)
        $pres.Close()
        $app.Quit()
    } else {
        throw "Unsupported kind: $Kind"
    }
    Write-Output 'OK'
} catch {
    Write-Output ('ERR: ' + $_.Exception.Message)
    exit 1
} finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($doc) { try { $doc.Close($false) } catch {} }
    if ($pres) { try { $pres.Close() } catch {} }
    if ($app) {
        try { $app.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
