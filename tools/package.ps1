# SchemaAI 桌面端打包脚本
#
# 产物（干净、便携，与常规 Windows 软件一致）：
#   dist\SchemaAI-<版本>\
#       SchemaAI.exe           主程序（内嵌界面、加载项、Office 文档模板与图标）
#       WebView2Loader.dll     WebView2 加载器（系统必需）
#   dist\SchemaAI-<版本>.zip
#
# 说明：无安装脚本；数据默认保存在程序目录的 data\ 下。快捷方式、移除 Office 集成
#       等操作均在软件「关于」页面内完成。
#
# 用法：pwsh -File tools/package.ps1 [-Profile release]

param(
    [string]$Profile = "release",
    [string]$TargetDir = "D:\tools\schemaai-build"
)

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$version = "2.0.0"
$cargoToml = Get-Content (Join-Path $root "Cargo.toml") -Raw
if ($cargoToml -match 'version\s*=\s*"([^"]+)"') { $version = $Matches[1] }

$outDir = Join-Path $TargetDir $Profile
$exe = Join-Path $outDir "SchemaAI.exe"
if (-not (Test-Path $exe)) { throw "未找到构建产物：$exe，请先执行 tools/build.ps1 -Release" }

$distRoot = Join-Path $root "dist"
$stage = Join-Path $distRoot "SchemaAI-$version"
if (Test-Path $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
New-Item -ItemType Directory -Force $stage | Out-Null

Copy-Item -LiteralPath $exe -Destination $stage -Force
$loader = Join-Path $outDir "WebView2Loader.dll"
if (-not (Test-Path $loader)) {
    $loader = Get-ChildItem "$env:USERPROFILE\.cargo\registry\src" -Recurse -Filter "WebView2Loader.dll" -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match '\\x64\\' } |
        Select-Object -First 1 -ExpandProperty FullName
}
if (-not $loader -or -not (Test-Path $loader)) {
    throw "缺少 WebView2Loader.dll，请先执行 tools/build.ps1 -Release"
}
Copy-Item -LiteralPath $loader -Destination $stage -Force

$zip = Join-Path $distRoot "SchemaAI-$version.zip"
if (Test-Path $zip) { Remove-Item -LiteralPath $zip -Force }
Compress-Archive -Path (Join-Path $stage "*") -DestinationPath $zip -CompressionLevel Optimal

Write-Host "打包完成：" -ForegroundColor Green
Get-ChildItem $stage | ForEach-Object { Write-Host ("  " + $_.Name + "  " + [Math]::Round($_.Length / 1KB, 0) + " KB") }
Write-Host ("  -> " + $zip)
