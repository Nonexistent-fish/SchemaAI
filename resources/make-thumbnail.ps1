param([string]$Src, [string]$Out)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
Add-Type -AssemblyName System.Drawing

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' })[0]
function Await($WinRtTask, $ResultType) {
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
function AwaitAction($WinRtTask) {
    $netTask = $asTaskAction.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
}
[Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime] | Out-Null
[Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime] | Out-Null
[Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime] | Out-Null

$tempDir = [System.IO.Path]::GetDirectoryName($Out)
if (-not (Test-Path $tempDir)) { New-Item -ItemType Directory -Path $tempDir -Force | Out-Null }
$tempName = "thumb-" + [Guid]::NewGuid().ToString('N')
$pdf = Join-Path $tempDir ($tempName + ".pdf")
$raw = Join-Path $tempDir ($tempName + ".png")
$ext = [System.IO.Path]::GetExtension($Src).ToLowerInvariant()
$app = $null
$doc = $null
$wb = $null
try {
    if ($ext -eq '.docx' -or $ext -eq '.doc') {
        $app = New-Object -ComObject Word.Application
        $app.Visible = $false
        $app.DisplayAlerts = 0
        $doc = $app.Documents.Open($Src, $false, $true)
        $doc.ExportAsFixedFormat($pdf, 17)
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
        $ws.ExportAsFixedFormat(0, $pdf)
        $wb.Close($false)
        $wb = $null
        $app.Quit()
        $app = $null
    } else {
        throw "Unsupported file type: $ext"
    }

    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdf)) ([Windows.Storage.StorageFile])
    $pdfDoc = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $page = $pdfDoc.GetPage(0)
    $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    $opts.DestinationWidth = [uint32]900
    AwaitAction ($page.RenderToStreamAsync($stream, $opts))
    $netStream = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream.GetInputStreamAt(0))
    $outFile = [System.IO.File]::Create($raw)
    $netStream.CopyTo($outFile)
    $outFile.Close()
    $netStream.Close()
    $stream.Dispose()

    $canvas = New-Object System.Drawing.Bitmap 600, 849
    $g = [System.Drawing.Graphics]::FromImage($canvas)
    $g.Clear([System.Drawing.Color]::White)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $img = [System.Drawing.Image]::FromFile($raw)
    $scale = [Math]::Min(600.0 / $img.Width, 849.0 / $img.Height)
    $dw = [int]($img.Width * $scale)
    $dh = [int]($img.Height * $scale)
    $dx = [int]((600 - $dw) / 2)
    $dy = [int]((849 - $dh) / 2)
    $g.DrawImage($img, $dx, $dy, $dw, $dh)
    $img.Dispose()
    $g.Dispose()
    $outDir = Split-Path -Parent $Out
    if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
    $canvas.Save($Out, [System.Drawing.Imaging.ImageFormat]::Png)
    $canvas.Dispose()
    Write-Output 'OK'
} catch {
    Write-Output ('ERR: ' + $_.Exception.Message)
    exit 1
} finally {
    if ($doc) { try { $doc.Close($false) } catch { } }
    if ($wb) { try { $wb.Close($false) } catch { } }
    if ($app) { try { $app.Quit() } catch { } }
    if (Test-Path $pdf) { Remove-Item $pdf -Force -ErrorAction SilentlyContinue }
    if (Test-Path $raw) { Remove-Item $raw -Force -ErrorAction SilentlyContinue }
}
