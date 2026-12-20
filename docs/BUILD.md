# 构建说明（Windows，无管理员权限）

SchemaAI 桌面端使用 **Rust GNU (MinGW) 目标**，但为了避开两个常见坑：

1. 没有管理员权限安装 Visual Studio Build Tools（MSVC 工具链）；
2. 仓库位于中文路径（`D:\项目\SchemaAI`），MSYS2 的 `ld` / `dlltool` 对中文路径支持有缺陷；

最终方案是：

- **链接器使用 Rust 自带的 `rust-lld`**（原生 Rust 程序，Unicode 路径安全）；
- 运行时库使用 Rust toolchain 内置的 **self-contained MinGW 库**；
- 只有 `windows-*` crates 生成 raw-dylib 导入库时需要 MSYS2 的 `dlltool`，因此把**构建输出目录**
  固定到 ASCII 路径（`.cargo/config.toml` 中 `build.target-dir = "D:/tools/schemaai-build"`）。

## 1. 一键准备工具链

```powershell
pwsh -File tools/setup-toolchain.ps1
```

脚本会完成（全程当前用户，无需管理员）：

1. 从 USTC 镜像下载 `rustup-init.exe` 并安装 `1.95.0-x86_64-pc-windows-gnu` 工具链；
2. 从清华镜像下载 MSYS2 base 并安装 `mingw-w64-x86_64-gcc`（只为获得 `dlltool` / `windres`）；
3. 把 `rust-lld.exe` 复制到 `%USERPROFILE%\.cargo\bin`（以满足 `.cargo/config.toml` 的 `linker = "rust-lld"`）；
4. 配置 `~/.cargo/config.toml` 使用国内 rsproxy 稀疏索引加速依赖下载。

若已有可用工具链，可跳过脚本，手动保证：

- `rustup` 默认工具链为 `1.95.0-x86_64-pc-windows-gnu`（`rust-toolchain.toml` 已固定）；
- `PATH` 中有 `dlltool.exe`（MinGW-w64 bin 目录）与 `cargo\bin`；
- `rust-lld.exe` 可在 `PATH` 中找到；
- `D:\tools\tmp` 存在（`.cargo/config.toml` 将其设为构建临时目录，避免中文 `%TEMP%`）。

## 2. 构建

```powershell
pwsh -File tools/build.ps1                # debug
pwsh -File tools/build.ps1 -Release       # release
```

脚本会设置好 `PATH` / `CARGO_TARGET_DIR` / `TMP`，并在构建完成后把 `WebView2Loader.dll`
复制到可执行文件旁边（WebView2 运行时依赖，必须与 exe 同目录）。

构建产物：

- debug：`D:\tools\schemaai-build\debug\SchemaAI.exe`
- release：`D:\tools\schemaai-build\release\SchemaAI.exe`

> 为什么不直接用 `cargo build`？
> `rust-lld` 与 `dlltool` 都需要在 PATH 中，且构建目录必须是 ASCII 路径。
> `tools/build.ps1` 已封装这些环境变量；直接调用 `cargo build` 时请自行设置。

## 3. 打包

```powershell
pwsh -File tools/build.ps1 -Release -Package
```

输出干净的两文件绿色目录（与常见 Windows 软件一致）：

- `dist\SchemaAI-<版本>\SchemaAI.exe`（内嵌界面、加载项资源、Office 文档模板与图标）
- `dist\SchemaAI-<版本>\WebView2Loader.dll`（WebView2 系统组件加载器）
- `dist\SchemaAI-<版本>.zip`

无安装脚本/批处理文件。运行后所有数据默认保存在程序目录的 `data\` 下（配置、日志、证书、
加载项 manifest、生成的工作文档、WebView2 缓存）；快捷方式创建、移除 Office 集成等操作在
软件「关于」页面内完成。若程序目录不可写（如放在 Program Files），自动回退到
`%APPDATA%\SchemaAI`。

## 4. 常见问题

| 现象 | 原因 / 处理 |
| --- | --- |
| `error: linking with rust-lld failed` / 找不到 `rust-lld` | 把 toolchain 中的 `rust-lld.exe` 复制到 `%USERPROFILE%\.cargo\bin`，或改用 `tools/build.ps1` |
| `error calling dlltool 'dlltool.exe': program not found` | PATH 中没有 `dlltool.exe`；确认已安装 MinGW-w64 并在 `tools/build.ps1` 的 `MingwBin` 中 |
| 中文路径相关 `No such file or directory`（链接期） | 确认 `CARGO_TARGET_DIR` / `build.target-dir` 为 ASCII 路径，且 `TMP` 指向 ASCII 目录 |
| 启动提示缺少 `WebView2Loader.dll` | `tools/build.ps1` 会自动复制；手动构建时请从 `webview2-com-sys` crate 的 `x64` 目录复制到 exe 旁 |
| 程序启动后窗口白屏 | 检查 WebView2 Runtime 是否安装（Windows 11 通常自带），以及 `schemaai.log` |
| Office 里看不到「AI 助手」 | 完全关闭 Word/Excel 后重新打开；或使用桌面端「打开 Word 工作文档」；也可在「开始 → 加载项 → 开发人员加载项 → SchemaAI」手动加载 |

## 5. 依赖与镜像

- Rust 工具链：USTC 镜像 `https://mirrors.ustc.edu.cn/rust-static`
- MSYS2：清华镜像 `https://mirrors.tuna.tsinghua.edu.cn/msys2`
- crates.io：rsproxy 稀疏索引 `https://rsproxy.cn/index/`（`~/.cargo/config.toml`）
- npm（仅构建期辅助验证工具需要，不参与运行时）：
  `office-addin-dev-settings`、`office-addin-manifest`（用于官方 manifest 校验与 sideload 验证）
