//! 旧版 Office 格式自动转换：xls → xlsx、doc → docx、ppt → pptx。
//!
//! 通过本机已安装的 Microsoft Office COM 接口另存为新格式（无界面、静默），
//! 由「设置 → 通用 → 自动转换旧格式」开关控制是否启用。

use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant};

use serde_json::Value;

use crate::paths::Paths;

const CREATE_NO_WINDOW: u32 = 0x0800_0000;
const CONVERT_SCRIPT: &str = include_str!("../resources/convert-legacy.ps1");
const CONVERT_TIMEOUT: Duration = Duration::from_secs(120);

#[derive(Clone, Copy)]
enum Kind {
    Excel,
    Word,
    PowerPoint,
}

impl Kind {
    fn as_str(self) -> &'static str {
        match self {
            Self::Excel => "excel",
            Self::Word => "word",
            Self::PowerPoint => "powerpoint",
        }
    }
}

/// 旧格式对应的新格式扩展名；非旧格式返回 None。
pub fn legacy_target(ext: &str) -> Option<&'static str> {
    match ext.to_ascii_lowercase().as_str() {
        "xls" => Some("xlsx"),
        "doc" => Some("docx"),
        "ppt" => Some("pptx"),
        _ => None,
    }
}

pub fn is_legacy_path(path: &Path) -> bool {
    path.extension()
        .map(|ext| ext.to_string_lossy().to_ascii_lowercase())
        .map(|ext| legacy_target(&ext).is_some())
        .unwrap_or(false)
}

pub fn auto_convert_enabled(cfg: &Value) -> bool {
    cfg.get("app")
        .and_then(|app| app.get("autoConvertLegacy"))
        .and_then(Value::as_bool)
        .unwrap_or(true)
}

fn kind_for(path: &Path) -> Option<Kind> {
    let ext = path
        .extension()
        .map(|value| value.to_string_lossy().to_ascii_lowercase())
        .unwrap_or_default();
    match ext.as_str() {
        "xls" | "xlsx" | "xlsm" => Some(Kind::Excel),
        "doc" | "docx" => Some(Kind::Word),
        "ppt" | "pptx" => Some(Kind::PowerPoint),
        _ => None,
    }
}

fn run_conversion(paths: &Paths, src: &Path, dest: &Path) -> Result<(), String> {
    let Some(kind) = kind_for(src) else {
        return Err("不支持的文件类型".to_string());
    };
    if let Some(parent) = dest.parent() {
        std::fs::create_dir_all(parent).map_err(|e| format!("创建转换输出目录失败: {e}"))?;
    }
    let _ = std::fs::remove_file(dest);

    let temp_dir = paths.data_dir.join("temp");
    std::fs::create_dir_all(&temp_dir).map_err(|e| format!("创建临时目录失败: {e}"))?;
    let script = temp_dir.join("convert-legacy.ps1");
    std::fs::write(&script, CONVERT_SCRIPT).map_err(|e| format!("写入转换脚本失败: {e}"))?;

    let mut child = Command::new("powershell.exe")
        .args(["-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File"])
        .arg(&script)
        .arg("-Src")
        .arg(src)
        .arg("-Dst")
        .arg(dest)
        .arg("-Kind")
        .arg(kind.as_str())
        .creation_flags(CREATE_NO_WINDOW)
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .map_err(|e| format!("启动旧格式转换失败: {e}"))?;

    let started = Instant::now();
    loop {
        match child.try_wait() {
            Ok(Some(_)) => break,
            Ok(None) => {
                if started.elapsed() > CONVERT_TIMEOUT {
                    let _ = child.kill();
                    let _ = child.wait();
                    return Err("旧格式转换超时（请确认 Office 可正常启动后重试）".to_string());
                }
                std::thread::sleep(Duration::from_millis(200));
            }
            Err(error) => {
                let _ = child.kill();
                return Err(format!("旧格式转换进程异常: {error}"));
            }
        }
    }

    let output = child
        .wait_with_output()
        .map_err(|e| format!("读取转换结果失败: {e}"))?;
    let stdout = String::from_utf8_lossy(&output.stdout).trim().to_string();
    let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();

    let ok = std::fs::metadata(dest)
        .map(|meta| meta.len() > 0)
        .unwrap_or(false);
    if ok {
        Ok(())
    } else {
        let detail = if !stdout.is_empty() { stdout } else { stderr };
        Err(format!(
            "旧格式转换失败：{}",
            if detail.is_empty() {
                "Office 未能输出新格式文件".to_string()
            } else {
                detail
            }
        ))
    }
}

/// 把 src 转换为 dest（dest 的扩展名须为新格式）。
pub fn convert_file(paths: &Paths, src: &Path, dest: &Path) -> Result<(), String> {
    crate::logger::info(format!(
        "开始转换旧格式: {} → {}",
        src.display(),
        dest.display()
    ));
    run_conversion(paths, src, dest)?;
    crate::logger::info(format!("旧格式转换完成: {}", dest.display()));
    Ok(())
}

/// 打开旧格式文件时：转换到 data/converted/ 下并返回新文件路径。
pub fn convert_for_open(paths: &Paths, src: &Path) -> Result<PathBuf, String> {
    let ext = src
        .extension()
        .map(|value| value.to_string_lossy().to_ascii_lowercase())
        .unwrap_or_default();
    let target = legacy_target(&ext).ok_or_else(|| "不是旧版 Office 格式".to_string())?;
    let stem = src
        .file_stem()
        .map(|value| value.to_string_lossy().to_string())
        .unwrap_or_else(|| "converted".to_string());
    let stamp = chrono::Local::now().format("%Y%m%d%H%M%S");
    let dest = paths
        .data_dir
        .join("converted")
        .join(format!("{stem}_{stamp}.{target}"));
    convert_file(paths, src, &dest)?;
    Ok(dest)
}
