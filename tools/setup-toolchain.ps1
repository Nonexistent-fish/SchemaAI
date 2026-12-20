# SchemaAI 桌面端 Rust 工具链一键准备脚本
#
# 适用于 Windows 10/11、**无需管理员权限**。
# 完成内容：
#   1. 通过 USTC 镜像安装 rustup（GNU 工具链 1.95.0-x86_64-pc-windows-gnu）；
#   2. 通过清华镜像安装 MSYS2 base 与 MinGW-w64 gcc（提供 dlltool / windres）；
#   3. 复制 rust-lld.exe 到 %USERPROFILE%\.cargo\bin（本项目链接器）；
#   4. 配置 ~/.cargo/config.toml 使用 rsproxy 稀疏索引加速依赖下载。
#
# 用法：pwsh -File tools/setup-toolchain.ps1 [-ToolsDir D:\tools]

param(
    [string]$ToolsDir = "D:\tools"
)

$ErrorActionPreference = "Stop"
$PSNativeCommandUseErrorActionPreference = $false

$logPath = Join-Path $ToolsDir "schemaai-setup.log"
New-Item -ItemType Directory -Force $ToolsDir | Out-Null
function Log($message) {
    $line = "[$(Get-Date -Format 'HH:mm:ss')] $message"
    Add-Content -Path $logPath -Value $line -Encoding utf8
    Write-Host $line
}

$cargoBin = Join-Path $env:USERPROFILE ".cargo\bin"
$msysDir = Join-Path $ToolsDir "msys64"
$mingwBin = Join-Path $msysDir "mingw64\bin"
$tmpDir = Join-Path $ToolsDir "tmp"
New-Item -ItemType Directory -Force $tmpDir | Out-Null

# ---------- 1. rustup / Rust GNU 工具链 ----------
if (-not (Test-Path (Join-Path $cargoBin "rustc.exe"))) {
    Log "[1/4] 下载 rustup-init（USTC 镜像）"
    $rustupInit = Join-Path $ToolsDir "rustup-init.exe"
    curl.exe -fsSL --retry 3 -o $rustupInit "https://mirrors.ustc.edu.cn/rust-static/rustup/dist/x86_64-pc-windows-gnu/rustup-init.exe"
    $env:RUSTUP_DIST_SERVER = "https://mirrors.ustc.edu.cn/rust-static"
    $env:RUSTUP_UPDATE_ROOT = "https://mirrors.ustc.edu.cn/rust-static/rustup"
    Log "[1/4] 安装 Rust GNU 工具链（1.95.0）"
    & $rustupInit -y --default-host x86_64-pc-windows-gnu --profile default --no-modify-path
} else {
    Log "[1/4] 已检测到 Rust 工具链，跳过安装"
}

# ---------- 2. MSYS2 / MinGW（dlltool、windres） ----------
if (-not (Test-Path (Join-Path $mingwBin "dlltool.exe"))) {
    Log "[2/4] 下载 MSYS2 base（清华镜像）"
    $msysArchive = Join-Path $ToolsDir "msys2-base.tar.xz"
    curl.exe -fsSL --retry 3 -o $msysArchive "https://mirrors.tuna.tsinghua.edu.cn/msys2/distrib/msys2-x86_64-latest.tar.xz"
    Log "[2/4] 解压 MSYS2"
    if (Test-Path $msysDir) { Remove-Item -Recurse -Force $msysDir }
    tar -xf $msysArchive -C $ToolsDir
    Log "[2/4] 配置 pacman 清华镜像"
    $mingwMirror = "Server = https://mirrors.tuna.tsinghua.edu.cn/msys2/mingw/`$repo/`n"
    $msysMirror = "Server = https://mirrors.tuna.tsinghua.edu.cn/msys2/msys/`$arch/`n"
    Set-Content -Path (Join-Path $msysDir "etc\pacman.d\mirrorlist.mingw") -Value $mingwMirror -Encoding ascii
    Set-Content -Path (Join-Path $msysDir "etc\pacman.d\mirrorlist.msys") -Value $msysMirror -Encoding ascii
    Log "[2/4] 安装 mingw-w64-x86_64-gcc（首次运行会初始化 MSYS2，可能需要几分钟）"
    $bash = Join-Path $msysDir "usr\bin\bash.exe"
    & $bash -lc "pacman -Sy --noconfirm --disable-download-timeout; pacman -S --noconfirm --needed --disable-download-timeout mingw-w64-x86_64-gcc"
} else {
    Log "[2/4] 已检测到 MinGW-w64 工具链，跳过安装"
}

# ---------- 3. rust-lld ----------
Log "[3/4] 复制 rust-lld.exe 到 cargo\bin"
$sysroot = & (Join-Path $cargoBin "rustc.exe") --print sysroot
$lldSource = Join-Path $sysroot "lib\rustlib\x86_64-pc-windows-gnu\bin\rust-lld.exe"
if (-not (Test-Path $lldSource)) {
    throw "未找到 rust-lld.exe：$lldSource。请确认已安装 1.95.0-x86_64-pc-windows-gnu 工具链。"
}
Copy-Item -LiteralPath $lldSource -Destination (Join-Path $cargoBin "rust-lld.exe") -Force

# ---------- 4. cargo 镜像 ----------
Log "[4/4] 配置 cargo 镜像（rsproxy）"
$cargoConfig = Join-Path $env:USERPROFILE ".cargo\config.toml"
$mirror = @"
[source.crates-io]
replace-with = "rsproxy-sparse"

[source.rsproxy-sparse]
registry = "sparse+https://rsproxy.cn/index/"

[net]
git-fetch-with-cli = true
"@
if (Test-Path $cargoConfig) {
    Copy-Item $cargoConfig "$cargoConfig.bak" -Force
}
Set-Content -Path $cargoConfig -Value $mirror -Encoding utf8

Log "完成。构建请执行：pwsh -File tools/build.ps1"
Log "（若 MinGW 不在 $ToolsDir\msys64\mingw64\bin，请调整 tools/build.ps1 的 -MingwBin 参数）"
