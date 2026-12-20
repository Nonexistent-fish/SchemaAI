//! 路径常量与目录管理。
//!
//! 便携化设计：所有用户数据默认放在**软件所在目录**的 `data\` 下：
//!   <程序目录>\data\config.json / logs\ / certs\ / addin\ / documents\ / webview2\
//! 仅当程序目录不可写（例如放在 Program Files）时，才回退到 %APPDATA%\SchemaAI。

use std::env;
use std::fs;
use std::path::{Path, PathBuf};

use crate::logger;

#[derive(Debug, Clone)]
pub struct Paths {
    /// 可执行文件所在目录（安装后即程序目录）
    pub exe_dir: PathBuf,
    /// 用户数据根目录
    pub data_dir: PathBuf,
    /// 是否为「数据放在软件目录」的便携模式
    pub portable: bool,
}

impl Paths {
    pub fn new() -> Self {
        let exe = env::current_exe().unwrap_or_else(|_| PathBuf::from("SchemaAI.exe"));
        let exe_dir = exe
            .parent()
            .map(|p| p.to_path_buf())
            .unwrap_or_else(|| PathBuf::from("."));

        let portable_dir = exe_dir.join("data");
        let portable = is_writable_dir(&portable_dir);
        let data_dir = if portable {
            portable_dir
        } else {
            env::var_os("APPDATA")
                .map(PathBuf::from)
                .unwrap_or_else(|| exe_dir.clone())
                .join("SchemaAI")
        };

        let paths = Self {
            exe_dir,
            data_dir,
            portable,
        };
        paths.migrate_legacy_appdata();
        paths
    }

    pub fn config_file(&self) -> PathBuf {
        self.data_dir.join("config.json")
    }

    pub fn state_file(&self) -> PathBuf {
        self.data_dir.join("state.json")
    }

    pub fn log_dir(&self) -> PathBuf {
        self.data_dir.join("logs")
    }

    pub fn certs_dir(&self) -> PathBuf {
        self.data_dir.join("certs")
    }

    pub fn addin_dir(&self) -> PathBuf {
        self.data_dir.join("addin")
    }

    pub fn installed_manifest(&self) -> PathBuf {
        self.addin_dir().join("manifest.xml")
    }

    /// 桌面端生成的 Office 工作文档目录
    pub fn documents_dir(&self) -> PathBuf {
        self.data_dir.join("documents")
    }

    /// 自定义模板文件的本地保存目录
    pub fn templates_dir(&self) -> PathBuf {
        self.data_dir.join("templates")
    }

    /// WebView2 浏览器数据目录（避免在程序目录生成 `SchemaAI.exe.WebView2` 文件夹）
    pub fn webview_data_dir(&self) -> PathBuf {
        self.data_dir.join("webview2")
    }

    /// 默认输出目录：文档\SchemaAI 输出
    pub fn default_save_dir(&self) -> PathBuf {
        env::var_os("USERPROFILE")
            .map(PathBuf::from)
            .unwrap_or_else(|| self.data_dir.clone())
            .join("Documents")
            .join("SchemaAI 输出")
    }

    pub fn ensure_dirs(&self) -> std::io::Result<()> {
        fs::create_dir_all(&self.data_dir)?;
        fs::create_dir_all(self.log_dir())?;
        fs::create_dir_all(self.certs_dir())?;
        fs::create_dir_all(self.addin_dir())?;
        fs::create_dir_all(self.documents_dir())?;
        fs::create_dir_all(self.templates_dir())?;
        Ok(())
    }

    /// 从旧版（%APPDATA%\SchemaAI）迁移配置、状态与证书，避免用户重新配置。
    fn migrate_legacy_appdata(&self) {
        if !self.portable {
            return;
        }
        let Some(old_root) = env::var_os("APPDATA").map(PathBuf::from).map(|p| p.join("SchemaAI"))
        else {
            return;
        };
        if old_root == self.data_dir || !old_root.is_dir() {
            return;
        }
        if self.config_file().exists() {
            return;
        }
        logger::info(format!(
            "检测到旧版数据目录，正在迁移到 {}",
            self.data_dir.display()
        ));
        let _ = fs::create_dir_all(&self.data_dir);
        for name in ["config.json", "state.json"] {
            let source = old_root.join(name);
            let target = self.data_dir.join(name);
            if source.is_file() && !target.exists() {
                let _ = fs::copy(&source, &target);
            }
        }
        for name in ["certs", "documents"] {
            let source = old_root.join(name);
            if source.is_dir() {
                let _ = copy_dir_all(&source, &self.data_dir.join(name));
            }
        }
        // 迁移完成后移除旧目录（旧版数据均由本程序生成）
        let _ = fs::remove_dir_all(&old_root);
    }
}

fn is_writable_dir(dir: &Path) -> bool {
    if fs::create_dir_all(dir).is_err() {
        return false;
    }
    let probe = dir.join(".write-test");
    match fs::write(&probe, b"ok") {
        Ok(_) => {
            let _ = fs::remove_file(&probe);
            true
        }
        Err(_) => false,
    }
}

fn copy_dir_all(source: &Path, target: &Path) -> std::io::Result<()> {
    fs::create_dir_all(target)?;
    for entry in fs::read_dir(source)? {
        let entry = entry?;
        let path = entry.path();
        let dest = target.join(entry.file_name());
        if path.is_dir() {
            copy_dir_all(&path, &dest)?;
        } else if !dest.exists() {
            let _ = fs::copy(&path, &dest);
        }
    }
    Ok(())
}
