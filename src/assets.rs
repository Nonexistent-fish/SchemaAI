//! 内嵌静态资源：Office 加载项与桌面端界面。
//!
//! 加载项资源采用「一次写入本地缓存」策略：
//! 启动时把内嵌资源同步到 `<程序目录>/data/addin/web/<版本>/`，
//! 之后 Office 只从本地缓存读取；仅当版本变化时重新写盘并更新 manifest 版本。

use std::fs;
use std::path::{Path, PathBuf};

use rust_embed::RustEmbed;

use sha2::{Digest, Sha256};
use std::sync::OnceLock;

use crate::state::StateStore;

#[derive(RustEmbed)]
#[folder = "addin/"]
pub struct AddinAssets;

#[derive(RustEmbed)]
#[folder = "renderer/"]
pub struct RendererAssets;

/// 加载项对外展示版本（与桌面端保持一致）
pub const ADDIN_VERSION: &str = "2.0.0";

/// Office 加载项 manifest 模板（含 `{{BASE_URL}}` / `{{VERSION}}` / `{{ADDIN_VERSION}}` 占位符）
pub const MANIFEST_TEMPLATE: &str = include_str!("../manifest/manifest.template.xml");

/// 首次启动时用于生成本机 HTTPS 证书的 PowerShell 脚本
pub const CERT_SCRIPT: &str = include_str!("../resources/install-cert.ps1");

/// 计算内嵌加载项资源内容指纹（名称+字节），用于缓存失效与版本化 URL。
fn content_hash() -> &'static str {
    static HASH: OnceLock<String> = OnceLock::new();
    HASH.get_or_init(|| {
        let mut hasher = Sha256::new();
        let mut names: Vec<String> = AddinAssets::iter().map(|name| name.to_string()).collect();
        names.sort();
        for name in &names {
            hasher.update(name.as_bytes());
            if let Some(file) = AddinAssets::get(name.as_str()) {
                hasher.update(&file.data);
            }
        }
        format!("{:x}", hasher.finalize())
    })
}

/// 版本化资源 token：`2.0.0-<内容指纹前8位>`。
/// 只要内嵌资源发生变化，token 就会改变，从而同时失效本机缓存与 Office/WebView2 缓存。
pub fn asset_token() -> String {
    format!("{ADDIN_VERSION}-{}", &content_hash()[..8])
}

/// 本地缓存目录：data/addin/web/<token>
pub fn web_cache_dir(data_dir: &Path) -> PathBuf {
    data_dir.join("addin").join("web").join(asset_token())
}

/// 确保本地缓存与内嵌资源版本一致：版本变化时整体刷新。
pub fn ensure_web_cache(data_dir: &Path, state: &StateStore) -> Result<PathBuf, String> {
    let target = web_cache_dir(data_dir);
    let token = asset_token();
    let marker = target.join(".version");
    let cached_version = fs::read_to_string(&marker).unwrap_or_default();
    let up_to_date = cached_version.trim() == token && target.is_dir();
    if !up_to_date {
        if target.exists() {
            let _ = fs::remove_dir_all(&target);
        }
        // 清理旧版本缓存目录，避免残留
        if let Some(parent) = target.parent() {
            if let Ok(entries) = fs::read_dir(parent) {
                for entry in entries.flatten() {
                    let path = entry.path();
                    if path.is_dir() && path != target {
                        let _ = fs::remove_dir_all(&path);
                    }
                }
            }
        }
        fs::create_dir_all(&target).map_err(|e| format!("创建加载项缓存目录失败: {e}"))?;
        for name in AddinAssets::iter() {
            let Some(file) = AddinAssets::get(name.as_ref()) else { continue };
            let path = target.join(name.as_ref());
            if let Some(parent) = path.parent() {
                let _ = fs::create_dir_all(parent);
            }
            fs::write(&path, &file.data)
                .map_err(|e| format!("写入加载项缓存失败({}): {e}", name))?;
        }
        let _ = fs::write(&marker, &token);
        crate::logger::info(format!("加载项资源已缓存到本机: {token} → {}", target.display()));
    } else {
        crate::logger::info(format!("加载项资源使用本机缓存 v{token}"));
    }
    state_update_version(state);
    Ok(target)
}

fn state_update_version(state: &StateStore) {
    let current = state.get();
    let token = asset_token();
    if current.addin_assets_version != token {
        state.update(|s| {
            s.addin_assets_version = token;
        });
    }
}

/// 读取缓存文件（不存在返回 None）。
pub fn read_cached_asset(data_dir: &Path, relative: &str) -> Option<Vec<u8>> {
    if relative.contains("..") {
        return None;
    }
    let path = web_cache_dir(data_dir).join(relative);
    fs::read(path).ok()
}

pub fn content_type(path: &str) -> &'static str {
    let lower = path.to_ascii_lowercase();
    match lower.rsplit('.').next() {
        Some("html") | Some("htm") => "text/html; charset=utf-8",
        Some("css") => "text/css; charset=utf-8",
        Some("js") => "application/javascript; charset=utf-8",
        Some("json") => "application/json; charset=utf-8",
        Some("svg") => "image/svg+xml",
        Some("png") => "image/png",
        Some("jpg") | Some("jpeg") => "image/jpeg",
        Some("gif") => "image/gif",
        Some("ico") => "image/x-icon",
        Some("woff") => "font/woff",
        Some("woff2") => "font/woff2",
        Some("xml") => "application/xml; charset=utf-8",
        Some("txt") => "text/plain; charset=utf-8",
        _ => "application/octet-stream",
    }
}
