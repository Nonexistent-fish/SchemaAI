# SchemaAI 桌面端 API 自动化测试
#
# 覆盖：本机服务、配置读写、加载项静态资源、HTTPS 证书、加载项注册表、文件保存、诊断接口。
# 用法：pwsh -File tools/api-test.ps1
# 说明：脚本会自动以 --serve 模式启动桌面端（若未运行），结束后恢复配置并退出服务。

$ErrorActionPreference = "Continue"
$PSNativeCommandUseErrorActionPreference = $false

$root = Split-Path -Parent $PSScriptRoot
$exe = Join-Path $root "target\release\SchemaAI.exe"
if (-not (Test-Path $exe)) { $exe = "D:\tools\schemaai-build\release\SchemaAI.exe" }
if (-not (Test-Path $exe)) { $exe = "D:\tools\schemaai-build\debug\SchemaAI.exe" }
if (-not (Test-Path $exe)) { throw "未找到 SchemaAI.exe，请先执行 tools/build.ps1" }

$base = "https://localhost:3000"
$utf8 = New-Object System.Text.UTF8Encoding($false)
$tempJson = Join-Path $env:TEMP "schemaai-test-body.json"
$serverProcess = $null
$passed = 0
$failed = 0
$failures = @()

function Write-JsonBody([string]$json) {
    [System.IO.File]::WriteAllText($tempJson, $json, $utf8)
}

function Invoke-Api([string]$method, [string]$path, [string]$jsonBody) {
    $args = @("-k", "-sS", "--max-time", "30", "-X", $method)
    if ($jsonBody) {
        Write-JsonBody $jsonBody
        $args += @("-H", "Content-Type: application/json", "--data-binary", "@$tempJson")
    }
    $args += "$base$path"
    $raw = & curl.exe @args 2>$null
    try { return ($raw | ConvertFrom-Json) } catch { return $null }
}

function Assert-True([string]$name, [bool]$condition, [string]$detail = "") {
    if ($condition) {
        $script:passed++
        Write-Host "  [PASS] $name" -ForegroundColor Green
    } else {
        $script:failed++
        $script:failures += $name
        Write-Host "  [FAIL] $name $detail" -ForegroundColor Red
    }
}

Write-Host "==> 启动测试服务（$exe）"
$existing = Get-Process SchemaAI -ErrorAction SilentlyContinue
if ($existing) {
    Write-Host "    已有 SchemaAI 在运行，直接使用其服务"
} else {
    $serverProcess = Start-Process -FilePath $exe -ArgumentList @("--serve", "--serve-seconds", "600") -PassThru -WindowStyle Hidden
    for ($i = 0; $i -lt 120; $i++) {
        Start-Sleep -Milliseconds 500
        $health = Invoke-Api "GET" "/api/health" $null
        if ($health -and $health.ok) { break }
    }
}

Write-Host "==> 1. 服务与健康检查"
$health = Invoke-Api "GET" "/api/health" $null
Assert-True "GET /api/health 返回 ok" ($null -ne $health -and $health.ok)
Assert-True "HTTPS 已启用" ($null -ne $health -and $health.server.tls)
Assert-True "服务器版本号存在" ($null -ne $health -and -not [string]::IsNullOrEmpty($health.app.version))

Write-Host "==> 2. 配置读写"
$original = Invoke-Api "GET" "/api/config" $null
Assert-True "GET /api/config 返回配置" ($null -ne $original -and $null -ne $original.config)
$probeTeacher = "自动化测试教师" + (Get-Random)
$patched = Invoke-Api "POST" "/api/config" "{`"config`":{`"teacher`":`"$probeTeacher`"}}"
Assert-True "POST /api/config 写入成功" ($null -ne $patched -and $patched.config.teacher -eq $probeTeacher)
$reread = Invoke-Api "GET" "/api/config" $null
Assert-True "配置已持久化" ($null -ne $reread -and $reread.config.teacher -eq $probeTeacher)
Assert-True "配置 rev 递增" ($reread.rev -gt $original.rev)

Write-Host "==> 3. 加载项静态资源"
foreach ($item in @(
    @{ path = "/Home.html"; keyword = "SchemaAI" },
    @{ path = "/config-client.js"; keyword = "SchemaConfig" },
    @{ path = "/core.js"; keyword = "DEFAULT_SYLLABUS_ROWS" },
    @{ path = "/ui-router.js"; keyword = "Office.onReady" },
    @{ path = "/app/index.html"; keyword = "sidebar-nav" },
    @{ path = "/app/app.js"; keyword = "renderOverview" },
    @{ path = "/Home.css"; keyword = "--accent-color" }
)) {
    $body = & curl.exe -k -sS --max-time 20 "$base$($item.path)" 2>$null
    Assert-True "资源可访问：$($item.path)" ($null -ne $body -and $body.Length -gt 100 -and $body -match $item.keyword)
}
$logoSize = & curl.exe -k -sS --max-time 20 -o NUL -w "%{http_code}" "$base/Images/Button32x32.png" 2>$null
Assert-True "加载项图标可访问" ($logoSize -eq "200")
$assetInfo = Invoke-Api "GET" "/api/addin/status" $null
$assetToken = $assetInfo.addin.assetsToken
$versionedStatus = & curl.exe -k -sS --max-time 20 -o NUL -w "%{http_code}" "$base/addin/$assetToken/Home.html" 2>$null
Assert-True "版本化加载项资源可访问" ($versionedStatus -eq "200")

Write-Host "==> 4. 加载项注册与 manifest"
$addin = Invoke-Api "GET" "/api/addin/status" $null
Assert-True "加载项已注册" ($null -ne $addin -and $addin.addin.installed)
Assert-True "加载项版本为 2.0.0" ($null -ne $addin -and "$($addin.addin.manifestVersion)".StartsWith("2.0.0"))
Assert-True "资源缓存版本为 2.0.0" ($null -ne $addin -and $addin.addin.assetsVersion -eq "2.0.0")
$manifestPath = $addin.addin.expectedPath
Assert-True "manifest 文件存在" (Test-Path -LiteralPath $manifestPath)
if (Test-Path -LiteralPath $manifestPath) {
    $manifestText = [System.IO.File]::ReadAllText($manifestPath, [System.Text.Encoding]::UTF8)
    Assert-True "manifest 包含正确 Id" ($manifestText -match "a1b2c3d4-e5f6-4a5b-8c9d-0e1f2a3b4c5d")
    Assert-True "manifest 指向本机 HTTPS 服务" ($manifestText -match "https://localhost:")
}
$regValue = (Get-ItemProperty "HKCU:\Software\Microsoft\Office\16.0\WEF\Developer" -ErrorAction SilentlyContinue)."a1b2c3d4-e5f6-4a5b-8c9d-0e1f2a3b4c5d"
Assert-True "Office Developer 注册表已写入" ($regValue -eq $manifestPath)

Write-Host "==> 5. HTTPS 证书"
$cert = Invoke-Api "GET" "/api/addin/diagnostics" $null
Assert-True "证书已受信任" ($null -ne $cert -and $cert.cert.trusted)
Assert-True "证书有效期存在" ($null -ne $cert -and -not [string]::IsNullOrEmpty($cert.cert.notAfter))

Write-Host "==> 6. 保存文件到配置目录"
$saveDir = Join-Path $env:TEMP ("schemaai-save-" + (Get-Random))
New-Item -ItemType Directory -Force $saveDir | Out-Null
Invoke-Api "POST" "/api/config" ("{`"config`":{`"savePath`":`"" + ($saveDir -replace '\\', '\\') + "`"}}") | Out-Null
$content = "SchemaAI 自动化测试内容"
$base64 = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($content))
$saveResult = Invoke-Api "POST" "/api/save-file" "{`"fileName`":`"api-test.txt`",`"base64`":`"$base64`"}"
Assert-True "save-file 返回成功" ($null -ne $saveResult -and $saveResult.ok)
$savedFile = Join-Path $saveDir "api-test.txt"
Assert-True "文件已写入配置目录" (Test-Path -LiteralPath $savedFile)
if (Test-Path -LiteralPath $savedFile) {
    Assert-True "保存内容正确" ([System.IO.File]::ReadAllText($savedFile) -eq $content)
}

Write-Host "==> 7. 最近文件 / 按路径打开 / AI 连通测试"
$recent = Invoke-Api "GET" "/api/recent-files" $null
Assert-True "recent-files 返回列表" ($null -ne $recent -and $recent.ok -and $null -ne $recent.files)
$openMissing = Invoke-Api "POST" "/api/office/open" '{"app":"word","path":"C:\\__schemaai_missing__.docx"}'
Assert-True "office/open 对不存在文件报错" ($null -ne $openMissing -and $openMissing.ok -eq $false)
$aiTest = Invoke-Api "POST" "/api/ai/test" '{"url":"","model":"","key":""}'
Assert-True "ai/test 对空配置返回失败" ($null -ne $aiTest -and $aiTest.ok -eq $false -and -not [string]::IsNullOrEmpty($aiTest.error))
$imagesEmpty = Invoke-Api "POST" "/api/images/search" '{"query":"","count":2}'
Assert-True "图片搜索对空关键词返回失败" ($null -ne $imagesEmpty -and $imagesEmpty.ok -eq $false)
$chatInvalid = Invoke-Api "POST" "/api/ai/chat" '{"messages":[{"role":"user","content":"ping"}]}'
Assert-True "ai/chat 未配置接口时返回失败" ($null -ne $chatInvalid -and $chatInvalid.ok -eq $false)

Write-Host "==> 8. 应用信息与清理"
$info = Invoke-Api "GET" "/api/app/info" $null
Assert-True "app/info 返回版本与目录" ($null -ne $info -and -not [string]::IsNullOrEmpty($info.version) -and (Test-Path $info.dataDir))
Assert-True "数据目录位于软件目录（便携）" ($null -ne $info -and $info.portable -and $info.dataDir.StartsWith($info.exeDir, [System.StringComparison]::OrdinalIgnoreCase))

# 恢复原始配置
if ($original -and $original.config) {
    $restoreJson = @{ config = $original.config } | ConvertTo-Json -Depth 20 -Compress
    Invoke-Api "POST" "/api/config" $restoreJson | Out-Null
}
Remove-Item -Recurse -Force $saveDir -ErrorAction SilentlyContinue
Remove-Item $tempJson -ErrorAction SilentlyContinue

if ($serverProcess) {
    Stop-Process -Id $serverProcess.Id -Force -ErrorAction SilentlyContinue
}

Write-Host ""
Write-Host "================ 测试结果 ================" -ForegroundColor Cyan
Write-Host "通过：$passed    失败：$failed"
if ($failed -gt 0) {
    Write-Host "失败项：" -ForegroundColor Red
    $failures | ForEach-Object { Write-Host "  - $_" -ForegroundColor Red }
    exit 1
}
Write-Host "全部通过 ✅" -ForegroundColor Green
exit 0
