//! 极简文件日志（按天滚动）。

use std::fs::{self, File, OpenOptions};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::{Mutex, OnceLock};

use chrono::Local;

struct Logger {
    dir: PathBuf,
    inner: Mutex<Option<(String, File)>>,
}

static LOGGER: OnceLock<Logger> = OnceLock::new();

pub fn init(log_dir: &Path) {
    let _ = fs::create_dir_all(log_dir);
    let _ = LOGGER.set(Logger {
        dir: log_dir.to_path_buf(),
        inner: Mutex::new(None),
    });
}

pub fn log(level: &str, message: &str) {
    let line = format!(
        "[{}] [{}] {}\n",
        Local::now().format("%Y-%m-%d %H:%M:%S%.3f"),
        level,
        message
    );
    // 仅 debug 构建输出到控制台（release 为 GUI 子系统，无控制台，避免无效写入）
    if cfg!(debug_assertions) {
        match level {
            "ERROR" => eprintln!("{line}"),
            _ => println!("{line}"),
        }
    }
    let Some(logger) = LOGGER.get() else { return };
    let day = Local::now().format("%Y-%m-%d").to_string();
    let mut guard = match logger.inner.lock() {
        Ok(g) => g,
        Err(_) => return,
    };
    let need_new = match guard.as_ref() {
        Some((current, _)) => *current != day,
        None => true,
    };
    if need_new {
        let path = logger.dir.join(format!("main-{day}.log"));
        if let Ok(file) = OpenOptions::new().create(true).append(true).open(path) {
            *guard = Some((day, file));
        }
    }
    if let Some((_, file)) = guard.as_mut() {
        let _ = file.write_all(line.as_bytes());
        let _ = file.flush();
    }
}

pub fn info(message: impl AsRef<str>) {
    log("INFO", message.as_ref());
}

pub fn warn(message: impl AsRef<str>) {
    log("WARN", message.as_ref());
}

pub fn error(message: impl AsRef<str>) {
    log("ERROR", message.as_ref());
}
