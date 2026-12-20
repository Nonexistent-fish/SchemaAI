//! Word / Excel 检测、启动、关闭与 Office 缓存清理。

use std::fs;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::{Mutex, OnceLock};
use std::time::{Duration, Instant};

use serde::Serialize;
use serde_json::{json, Value};
use winreg::enums::{HKEY_LOCAL_MACHINE, KEY_READ};
use winreg::RegKey;

use crate::logger;

/// 创建子进程时不弹出控制台窗口（避免界面反复闪黑框）
pub const CREATE_NO_WINDOW: u32 = 0x0800_0000;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum OfficeApp {
    Word,
    Excel,
}

impl OfficeApp {
    pub fn from_str(raw: &str) -> Option<Self> {
        match raw.to_ascii_lowercase().as_str() {
            "word" => Some(Self::Word),
            "excel" => Some(Self::Excel),
            _ => None,
        }
    }

    pub fn exe_name(self) -> &'static str {
        match self {
            Self::Word => "WINWORD.EXE",
            Self::Excel => "EXCEL.EXE",
        }
    }

    pub fn display_name(self) -> &'static str {
        match self {
            Self::Word => "Word",
            Self::Excel => "Excel",
        }
    }

    fn app_paths_key(self) -> &'static str {
        match self {
            Self::Word => {
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE"
            }
            Self::Excel => {
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\EXCEL.EXE"
            }
        }
    }
}

/// 通过注册表 App Paths 定位 Office 可执行文件。
pub fn find_exe(app: OfficeApp) -> Option<PathBuf> {
    let hklm = RegKey::predef(HKEY_LOCAL_MACHINE);
    if let Ok(key) = hklm.open_subkey_with_flags(app.app_paths_key(), KEY_READ) {
        if let Ok(value) = key.get_value::<String, _>("") {
            let path = PathBuf::from(value.trim().trim_matches('"'));
            if path.is_file() {
                return Some(path);
            }
        }
    }
    let fallbacks = [
        r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE",
        r"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE",
        r"C:\Program Files (x86)\Microsoft Office\Root\Office16\WINWORD.EXE",
    ];
    for candidate in fallbacks {
        let mut path = PathBuf::from(candidate);
        path.set_file_name(app.exe_name());
        if path.is_file() {
            return Some(path);
        }
    }
    None
}

fn cache() -> &'static Mutex<(Instant, Vec<String>)> {
    static CACHE: OnceLock<Mutex<(Instant, Vec<String>)>> = OnceLock::new();
    CACHE.get_or_init(|| Mutex::new((Instant::now() - Duration::from_secs(10), Vec::new())))
}

/// 当前正在运行的进程名列表（缓存 2 秒，避免频繁调用 tasklist）。
fn running_processes() -> Vec<String> {
    let guard = cache();
    if let Ok(mut locked) = guard.lock() {
        if locked.0.elapsed() < Duration::from_secs(2) {
            return locked.1.clone();
        }
        let mut names = Vec::new();
        if let Ok(output) = Command::new("tasklist")
            .args(["/FO", "CSV", "/NH"])
            .creation_flags(CREATE_NO_WINDOW)
            .output()
        {
            let text = String::from_utf8_lossy(&output.stdout);
            for line in text.lines() {
                if let Some(first) = line.split(',').next() {
                    let name = first.trim().trim_matches('"').to_ascii_uppercase();
                    if !name.is_empty() {
                        names.push(name);
                    }
                }
            }
        }
        locked.0 = Instant::now();
        locked.1 = names.clone();
        return names;
    }
    Vec::new()
}

pub fn is_running(app: OfficeApp) -> bool {
    let target = app.exe_name().to_ascii_uppercase();
    running_processes().iter().any(|name| name == &target)
}

pub fn any_running() -> bool {
    is_running(OfficeApp::Word) || is_running(OfficeApp::Excel)
}

/// 启动 Word / Excel，可附带要打开的文档路径。
pub fn launch(app: OfficeApp, document: Option<&Path>) -> Result<PathBuf, String> {
    let exe = find_exe(app).ok_or_else(|| {
        format!(
            "未检测到 {}，请确认已安装 Microsoft Office。",
            app.display_name()
        )
    })?;
    let mut command = Command::new(&exe);
    if let Some(doc) = document {
        command.arg(doc);
    }
    command
        .spawn()
        .map_err(|e| format!("启动 {} 失败: {e}", app.display_name()))?;
    logger::info(format!(
        "已启动 {}: {}",
        app.display_name(),
        exe.display()
    ));
    Ok(exe)
}

/// 强制关闭 Word / Excel（会丢失未保存内容，调用方必须先确认）。
pub fn close(app: OfficeApp) -> Result<(), String> {
    if !is_running(app) {
        return Ok(());
    }
    let status = Command::new("taskkill")
        .args(["/F", "/IM", app.exe_name()])
        .creation_flags(CREATE_NO_WINDOW)
        .status()
        .map_err(|e| format!("关闭 {} 失败: {e}", app.display_name()))?;
    if status.success() {
        logger::info(format!("已关闭 {}", app.display_name()));
        Ok(())
    } else {
        Err(format!("关闭 {} 失败（退出码 {:?}）", app.display_name(), status.code()))
    }
}

pub fn click_to_run_version() -> Option<String> {
    let hklm = RegKey::predef(HKEY_LOCAL_MACHINE);
    hklm.open_subkey_with_flags(
        r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
        KEY_READ,
    )
    .ok()
    .and_then(|key| key.get_value::<String, _>("VersionToReport").ok())
}

/// Office 安装与运行状态。
pub fn status() -> Value {
    let word = find_exe(OfficeApp::Word);
    let excel = find_exe(OfficeApp::Excel);
    json!({
        "installed": word.is_some() || excel.is_some(),
        "version": click_to_run_version(),
        "word": {
            "installed": word.is_some(),
            "path": word.map(|p| p.display().to_string()).unwrap_or_default(),
            "running": is_running(OfficeApp::Word),
        },
        "excel": {
            "installed": excel.is_some(),
            "path": excel.map(|p| p.display().to_string()).unwrap_or_default(),
            "running": is_running(OfficeApp::Excel),
        },
        "anyRunning": any_running(),
    })
}

fn wef_cache_dir() -> Option<PathBuf> {
    std::env::var_os("LOCALAPPDATA").map(|base| {
        PathBuf::from(base)
            .join("Microsoft")
            .join("Office")
            .join("16.0")
            .join("Wef")
    })
}

fn webview_web_cache_dirs() -> Vec<PathBuf> {
    let mut dirs = Vec::new();
    if let Some(local) = std::env::var_os("LOCALAPPDATA") {
        let packages = PathBuf::from(local).join("Packages");
        for package in [
            "Microsoft.Win32WebViewHost_cw5n1h2txyewy",
            "Microsoft.MicrosoftEdge_8wekyb3d8bbwe",
        ] {
            let root = packages.join(package).join("AC");
            if root.is_dir() {
                dirs.push(root);
            }
        }
    }
    dirs
}

/// 清理 Office 加载项缓存（仅当 Office 已关闭时）。
pub fn clear_addin_cache() -> Result<Vec<String>, String> {
    if any_running() {
        return Err("请先完全关闭 Word / Excel，再清理加载项缓存。".to_string());
    }
    let mut cleared = Vec::new();
    // 清理 WEF 注册表中的功能区/图标缓存，强制 Office 重新读取 manifest 图标
    let hkcu = RegKey::predef(winreg::enums::HKEY_CURRENT_USER);
    if let Ok(wef) = hkcu.open_subkey_with_flags(
        r"SOFTWARE\Microsoft\Office\16.0\WEF",
        winreg::enums::KEY_READ | winreg::enums::KEY_WRITE,
    ) {
        if wef.delete_subkey_all("Cache").is_ok() {
            cleared.push("HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Cache".to_string());
        }
    }
    if let Some(wef) = wef_cache_dir() {
        if wef.is_dir() {
            if let Ok(entries) = fs::read_dir(&wef) {
                for entry in entries.flatten() {
                    let path = entry.path();
                    let result = if path.is_dir() {
                        fs::remove_dir_all(&path)
                    } else {
                        fs::remove_file(&path)
                    };
                    if result.is_ok() {
                        cleared.push(path.display().to_string());
                    }
                }
            }
            cleared.push(wef.display().to_string());
        }
    }
    for dir in webview_web_cache_dirs() {
        // 包缓存目录仅清理 INetCache 子目录内容，避免破坏其它缓存结构
        for entry in fs::read_dir(&dir).into_iter().flatten().flatten() {
            let path = entry.path();
            let name = path
                .file_name()
                .map(|n| n.to_string_lossy().to_string())
                .unwrap_or_default();
            if name.eq_ignore_ascii_case("INetCache") {
                if let Ok(entries) = fs::read_dir(&path) {
                    for item in entries.flatten() {
                        let item_path = item.path();
                        let result = if item_path.is_dir() {
                            fs::remove_dir_all(&item_path)
                        } else {
                            fs::remove_file(&item_path)
                        };
                        if result.is_ok() {
                            cleared.push(item_path.display().to_string());
                        }
                    }
                }
            }
        }
    }
    logger::info(format!("已清理 Office 加载项缓存，共 {} 项", cleared.len()));
    Ok(cleared)
}
