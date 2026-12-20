//! 桌面端运行状态（证书指纹、manifest 版本、端口等），持久化到 state.json。

use std::fs;
use std::path::PathBuf;
use std::sync::{Arc, Mutex};

use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct State {
    /// manifest 版本号第 3 段（1.0.x.0），内容变化时自增
    #[serde(default)]
    pub manifest_version: u32,
    /// 不含版本号的 manifest 内容哈希（用于判断是否需要重装）
    #[serde(default)]
    pub manifest_hash: String,
    #[serde(default)]
    pub ca_thumbprint: String,
    #[serde(default)]
    pub leaf_thumbprint: String,
    #[serde(default)]
    pub cert_not_after: String,
    #[serde(default)]
    pub last_port: u16,
    #[serde(default)]
    pub last_install_at: String,
    #[serde(default)]
    pub last_install_version: String,
    /// manifest 版本号规则（v2 = 2.0.0.x，与桌面端版本对齐）
    #[serde(default)]
    pub version_scheme: String,
    /// 当前本机缓存的加载项资源版本
    #[serde(default)]
    pub addin_assets_version: String,
}

pub struct StateStore {
    file: PathBuf,
    inner: Mutex<State>,
}

impl StateStore {
    pub fn load(file: PathBuf) -> Arc<Self> {
        let state = fs::read_to_string(&file)
            .ok()
            .and_then(|text| serde_json::from_str::<State>(&text).ok())
            .unwrap_or_default();
        Arc::new(Self {
            file,
            inner: Mutex::new(state),
        })
    }

    pub fn get(&self) -> State {
        self.inner.lock().map(|g| g.clone()).unwrap_or_default()
    }

    pub fn update<F>(&self, f: F)
    where
        F: FnOnce(&mut State),
    {
        let snapshot = {
            let mut guard = match self.inner.lock() {
                Ok(g) => g,
                Err(_) => return,
            };
            f(&mut guard);
            guard.clone()
        };
        if let Ok(text) = serde_json::to_string_pretty(&snapshot) {
            let tmp = self.file.with_extension("json.tmp");
            if fs::write(&tmp, text).is_ok() {
                let _ = fs::rename(&tmp, &self.file);
            }
        }
    }
}

pub fn now_iso() -> String {
    chrono::Local::now().to_rfc3339()
}
