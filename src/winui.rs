//! Windows 原生交互：单实例、文件夹选择、打开目录、开机自启、消息框、快捷方式。

use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::Command;

use windows::core::HSTRING;
use windows::Win32::UI::WindowsAndMessaging::{
    FindWindowW, MessageBoxW, SetForegroundWindow, ShowWindow, MB_ICONERROR, MB_ICONINFORMATION,
    MB_ICONQUESTION, MB_OK, MB_YESNO, SW_RESTORE,
};
use winreg::enums::{HKEY_CURRENT_USER, KEY_READ};
use winreg::RegKey;

use crate::logger;

/// 创建子进程时不弹出控制台窗口（避免界面反复闪黑框）
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

const RUN_KEY: &str = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Run";
const RUN_VALUE: &str = "SchemaAI";
const MUTEX_NAME: &str = "SchemaAI_Desktop_SingleInstance";
pub const WINDOW_TITLE: &str = "SchemaAI 工作台";

/// 获取单实例互斥体；返回 false 表示已有实例在运行。
pub fn acquire_single_instance() -> bool {
    use windows::Win32::Foundation::{GetLastError, ERROR_ALREADY_EXISTS};
    use windows::Win32::System::Threading::CreateMutexW;

    let name = HSTRING::from(MUTEX_NAME);
    let handle = unsafe { CreateMutexW(None, true, &name) };
    match handle {
        Ok(handle) => {
            let already_exists = unsafe { GetLastError() } == ERROR_ALREADY_EXISTS;
            if already_exists {
                return false;
            }
            // HANDLE 无 Drop：不调用 CloseHandle 即可让互斥体在进程存活期间保持有效
            let _ = handle;
            true
        }
        Err(err) => {
            logger::warn(format!("创建单实例互斥体失败: {err}"));
            true
        }
    }
}

/// 尝试把已运行实例的窗口带到前台。
pub fn focus_existing_window() -> bool {
    unsafe {
        let title = HSTRING::from(WINDOW_TITLE);
        let hwnd = match FindWindowW(None, &title) {
            Ok(hwnd) => hwnd,
            Err(_) => return false,
        };
        let _ = ShowWindow(hwnd, SW_RESTORE);
        let _ = SetForegroundWindow(hwnd);
        true
    }
}

pub fn pick_folder(title: &str, default_path: Option<&Path>) -> Option<PathBuf> {
    let mut dialog = rfd::FileDialog::new().set_title(title);
    if let Some(path) = default_path {
        if path.is_dir() {
            dialog = dialog.set_directory(path);
        }
    }
    dialog.pick_folder()
}

/// 选择单个 Office 文件（.docx / .xlsx）
pub fn pick_office_file(title: &str, default_dir: Option<&Path>) -> Option<PathBuf> {
    let mut dialog = rfd::FileDialog::new()
        .set_title(title)
        .add_filter("Office 文档", &["docx", "xlsx", "doc", "xls"])
        .add_filter("Word 文档", &["docx", "doc"])
        .add_filter("Excel 文档", &["xlsx", "xls"]);
    if let Some(dir) = default_dir {
        if dir.is_dir() {
            dialog = dialog.set_directory(dir);
        }
    }
    dialog.pick_file()
}

pub fn open_path(path: &Path) -> Result<(), String> {
    Command::new("explorer.exe")
        .arg(path)
        .creation_flags(CREATE_NO_WINDOW)
        .spawn()
        .map(|_| ())
        .map_err(|e| format!("打开目录失败: {e}"))
}

pub fn open_url(url: &str) -> Result<(), String> {
    Command::new("cmd")
        .args(["/C", "start", "", url])
        .creation_flags(CREATE_NO_WINDOW)
        .spawn()
        .map(|_| ())
        .map_err(|e| format!("打开链接失败: {e}"))
}

pub fn autostart_enabled() -> bool {
    RegKey::predef(HKEY_CURRENT_USER)
        .open_subkey_with_flags(RUN_KEY, KEY_READ)
        .ok()
        .and_then(|key| key.get_value::<String, _>(RUN_VALUE).ok())
        .is_some()
}

pub fn set_autostart(enabled: bool) -> Result<(), String> {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    let (key, _) = hkcu
        .create_subkey(RUN_KEY)
        .map_err(|e| format!("写入开机自启项失败: {e}"))?;
    if enabled {
        let exe = std::env::current_exe().map_err(|e| format!("获取程序路径失败: {e}"))?;
        let value = format!("\"{}\"", exe.display());
        key.set_value(RUN_VALUE, &value)
            .map_err(|e| format!("写入开机自启项失败: {e}"))?;
        logger::info("已设置开机自启动");
    } else {
        let _ = key.delete_value(RUN_VALUE);
        logger::info("已取消开机自启动");
    }
    Ok(())
}

fn shortcut_paths() -> Vec<PathBuf> {
    let mut paths = Vec::new();
    if let Some(profile) = std::env::var_os("USERPROFILE") {
        let profile = PathBuf::from(profile);
        paths.push(profile.join("Desktop").join("SchemaAI.lnk"));
    }
    if let Some(appdata) = std::env::var_os("APPDATA") {
        paths.push(
            PathBuf::from(appdata)
                .join("Microsoft")
                .join("Windows")
                .join("Start Menu")
                .join("Programs")
                .join("SchemaAI.lnk"),
        );
    }
    paths
}

/// 在桌面与开始菜单创建快捷方式（使用系统 COM，脚本以隐藏窗口执行）。
pub fn create_shortcuts() -> Result<Vec<PathBuf>, String> {
    let exe = std::env::current_exe().map_err(|e| format!("获取程序路径失败: {e}"))?;
    let targets = shortcut_paths();
    let mut script = String::new();
    script.push_str("$ErrorActionPreference='Stop';");
    script.push_str("$shell=New-Object -ComObject WScript.Shell;");
    for target in &targets {
        let escaped_target = target.to_string_lossy().replace('\'', "''");
        let escaped_exe = exe.to_string_lossy().replace('\'', "''");
        let escaped_dir = exe
            .parent()
            .map(|p| p.to_string_lossy().replace('\'', "''"))
            .unwrap_or_default();
        script.push_str(&format!(
            "$s=$shell.CreateShortcut('{target}');$s.TargetPath='{exe}';$s.WorkingDirectory='{dir}';$s.IconLocation='{exe},0';$s.Description='SchemaAI 桌面端';$s.Save();",
            target = escaped_target,
            exe = escaped_exe,
            dir = escaped_dir
        ));
    }
    run_hidden_powershell(&script)?;
    logger::info("已创建桌面与开始菜单快捷方式");
    Ok(targets)
}

pub fn remove_shortcuts() -> Result<(), String> {
    for path in shortcut_paths() {
        let _ = std::fs::remove_file(&path);
    }
    Ok(())
}

fn run_hidden_powershell(script: &str) -> Result<(), String> {
    let output = Command::new("powershell.exe")
        .args([
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            script,
        ])
        .creation_flags(CREATE_NO_WINDOW)
        .output()
        .map_err(|e| format!("快捷方式操作失败: {e}"))?;
    if !output.status.success() {
        return Err(format!(
            "快捷方式操作失败: {}",
            String::from_utf8_lossy(&output.stderr).trim()
        ));
    }
    Ok(())
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MsgKind {
    Info,
    Error,
    Question,
}

/// 原生消息框：Question 返回是否选择了“是”。
pub fn message_box(title: &str, text: &str, kind: MsgKind) -> bool {
    let style = match kind {
        MsgKind::Info => MB_OK | MB_ICONINFORMATION,
        MsgKind::Error => MB_OK | MB_ICONERROR,
        MsgKind::Question => MB_YESNO | MB_ICONQUESTION,
    };
    let result = unsafe {
        MessageBoxW(
            None,
            &HSTRING::from(text),
            &HSTRING::from(title),
            style,
        )
    };
    if kind == MsgKind::Question {
        result == windows::Win32::UI::WindowsAndMessaging::IDYES
    } else {
        true
    }
}

pub fn confirm_exit() -> bool {
    message_box(
        "退出 SchemaAI",
        "SchemaAI 需要保持运行，Office 加载项才能正常使用。\n\n确定要退出吗？",
        MsgKind::Question,
    )
}
