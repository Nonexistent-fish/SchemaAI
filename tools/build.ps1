# SchemaAI 桌面端构建脚本（Windows / PowerShell 7+）
#
# 设计说明：
# - Rust 目标使用 x86_64-pc-windows-gnu，但链接器是 Rust 自带的 rust-lld，
#   运行时库使用 toolchain 内置 self-contained MinGW 库，因此无需 VS Build Tools；
# - windows-* crates 需要 MinGW 的 dlltool 生成导入库，而 MSYS2 工具不支持中文路径，
#   所以构建目录固定在 ASCII 路径（与 .cargo/config.toml 中的 build.target-dir 一致）。
#
# 用法：
#   pwsh -File tools/build.ps1                       # debug 构建
#   pwsh -File tools/build.ps1 -Release              # release 构建
#   pwsh -File tools/build.ps1 -Release -Package     # release 构建并打包到 dist/

param(
    [switch]$Release,
    [switch]$Package,
    [string]$MingwBin = "D:\tools\msys64\mingw64\bin",
    [string]$TargetDir = "D:\tools\schemaai-build"
)

$ErrorActionPreference = "Stop"
$PSNativeCommandUseErrorActionPreference = $false

$root = Split-Path -Parent $PSScriptRoot
$cargoBin = Join-Path $env:USERPROFILE ".cargo\bin"

if (-not (Test-Path (Join-Path $MingwBin "dlltool.exe"))) {
    throw "未找到 dlltool：$MingwBin。请先执行 tools/setup-toolchain.ps1 安装工具链。"
}
if (-not (Test-Path (Join-Path $cargoBin "cargo.exe"))) {
    throw "未找到 Cargo：$cargoBin。请先执行 tools/setup-toolchain.ps1。"
}

New-Item -ItemType Directory -Force $TargetDir | Out-Null
New-Item -ItemType Directory -Force "D:\tools\tmp" | Out-Null

$env:Path = "$MingwBin;$cargoBin;" + $env:Path
$env:CARGO_TARGET_DIR = $TargetDir
$env:TMP = "D:\tools\tmp"
$env:TEMP = "D:\tools\tmp"

# 确保 rust-lld.exe 在 PATH 中（cargo\bin 已被加入 PATH）
if (-not (Test-Path (Join-Path $cargoBin "rust-lld.exe"))) {
    $sysroot = & (Join-Path $cargoBin "rustc.exe") --print sysroot
    $lld = Join-Path $sysroot "lib\rustlib\x86_64-pc-windows-gnu\bin\rust-lld.exe"
    if (Test-Path $lld) {
        Copy-Item -LiteralPath $lld -Destination (Join-Path $cargoBin "rust-lld.exe") -Force
        Write-Host "==> 已复制 rust-lld.exe 到 $cargoBin" -ForegroundColor DarkGray
    } else {
        Write-Warning "未找到 rust-lld.exe，链接可能失败。"
    }
}

$profile = if ($Release) { "release" } else { "debug" }
$cargoArgs = @("build", "--manifest-path", (Join-Path $root "Cargo.toml"))
if ($Release) { $cargoArgs += @("--release") }

Write-Host "==> cargo $($cargoArgs -join ' ')" -ForegroundColor Cyan
& (Join-Path $cargoBin "cargo.exe") @cargoArgs
if ($LASTEXITCODE -ne 0) { throw "cargo build 失败（退出码 $LASTEXITCODE）" }

$outDir = Join-Path $TargetDir $profile
$exe = Join-Path $outDir "SchemaAI.exe"
if (-not (Test-Path $exe)) { throw "未找到构建产物：$exe" }

# WebView2Loader.dll 需要与可执行文件放在同一目录
function Find-WebView2Loader {
    $registryRoot = Join-Path $env:USERPROFILE ".cargo\registry\src"
    if (-not (Test-Path $registryRoot)) { return $null }
    $dll = Get-ChildItem -Path $registryRoot -Recurse -Filter "WebView2Loader.dll" -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match "\\x64\\" } |
        Select-Object -First 1
    if ($dll) { return $dll.FullName }
    return $null
}

$loader = Find-WebView2Loader
if ($loader) {
    Copy-Item -LiteralPath $loader -Destination (Join-Path $outDir "WebView2Loader.dll") -Force
    Write-Host "==> 已复制 WebView2Loader.dll" -ForegroundColor DarkGray
} else {
    Write-Warning "未找到 WebView2Loader.dll（可在 webview2-com-sys crate 的 x64 目录中找到）。"
}

Write-Host "构建完成：$exe" -ForegroundColor Green

if ($Package) {
    & (Join-Path $PSScriptRoot "package.ps1") -Profile $profile -TargetDir $TargetDir
}
