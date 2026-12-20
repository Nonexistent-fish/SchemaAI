//! Office 加载项自动装机：manifest 生成、注册表注册与状态诊断。
//!
//! 采用 Microsoft 官方开发工具（office-addin-dev-settings）相同的注册方式：
//! `HKCU\SOFTWARE\Microsoft\Office\16.0\WEF\Developer\<manifest Id>` = manifest 绝对路径，
//! 无需管理员权限；Word / Excel 在启动时自动读取该键。

use std::fs;
use std::path::PathBuf;

use serde_json::{json, Value};
use sha2::{Digest, Sha256};
use winreg::enums::{HKEY_CURRENT_USER, KEY_READ, KEY_WRITE};
use winreg::RegKey;

use crate::assets;
use crate::logger;
use crate::office;
use crate::paths::Paths;
use crate::state::{now_iso, StateStore};

pub const ADDIN_ID: &str = "a1b2c3d4-e5f6-4a5b-8c9d-0e1f2a3b4c5d";
const DEVELOPER_KEY: &str = r"SOFTWARE\Microsoft\Office\16.0\WEF\Developer";
const CATALOG_KEY: &str = r"SOFTWARE\Microsoft\Office\16.0\WEF\TrustedCatalogs";
const UI_CACHE_KEY: &str = r"SOFTWARE\Microsoft\Office\16.0\Common\CustomUIValidationCache";

#[derive(Debug, Clone)]
pub struct InstallReport {
    pub version: String,
    pub changed: bool,
    pub manifest_path: PathBuf,
    pub office_running: bool,
}

pub fn render_manifest(base_url: &str, version: &str) -> String {
    assets::MANIFEST_TEMPLATE
        .replace("{{BASE_URL}}", base_url)
        .replace("{{ADDIN_VERSION}}", &assets::asset_token())
        .replace("{{VERSION}}", version)
}

/// manifest 内容指纹（忽略版本号），用于判断是否需要升级版本并重新注册。
pub fn manifest_fingerprint(base_url: &str) -> String {
    let canonical = render_manifest(base_url, "0.0.0.0");
    let mut hasher = Sha256::new();
    hasher.update(canonical.as_bytes());
    format!("{:x}", hasher.finalize())
}

fn version_string(state: &crate::state::State) -> String {
    if state.version_scheme != "2" {
        "2.0.0.0".to_string()
    } else {
        format!("2.0.0.{}", state.manifest_version)
    }
}

/// 当前应写入 webextension 引用里的 manifest 版本号（供文档模板生成使用）。
pub fn current_version(state: &StateStore) -> String {
    version_string(&state.get())
}

fn write_manifest(paths: &Paths, content: &str) -> Result<(), String> {
    fs::create_dir_all(paths.addin_dir()).map_err(|e| format!("创建加载项目录失败: {e}"))?;
    let path = paths.installed_manifest();
    fs::write(&path, content).map_err(|e| format!("写入 manifest 失败: {e}"))?;
    logger::info(format!("已生成加载项 manifest: {}", path.display()));
    Ok(())
}

fn register_registry(manifest_path: &PathBuf) -> Result<(), String> {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    let (key, _) = hkcu
        .create_subkey(DEVELOPER_KEY)
        .map_err(|e| format!("创建 Office 加载项注册表键失败: {e}"))?;
    let value = manifest_path.to_string_lossy().to_string();
    key.set_value(ADDIN_ID, &value)
        .map_err(|e| format!("写入 Office 加载项注册表失败: {e}"))?;
    Ok(())
}

/// 安装 / 更新加载项：写入 manifest 并注册到当前用户注册表。
pub fn install(paths: &Paths, state: &StateStore, base_url: &str, port: u16) -> Result<InstallReport, String> {
    let fingerprint = manifest_fingerprint(base_url);
    let current = state.get();
    let manifest_exists = paths.installed_manifest().is_file();

    let mut changed = false;
    // 旧版本号规则（1.0.x.0）迁移为与桌面端一致的 2.0.0.x；首次安装即为 2.0.0.0
    if current.version_scheme != "2" {
        state.update(|s| {
            s.version_scheme = "2".to_string();
            s.manifest_version = 0;
            s.manifest_hash = fingerprint.clone();
        });
        changed = true;
    }
    let current = state.get();
    if fingerprint != current.manifest_hash {
        state.update(|s| {
            s.manifest_version = s.manifest_version.saturating_add(1);
            s.manifest_hash = fingerprint.clone();
        });
        changed = true;
    } else if !manifest_exists {
        changed = true;
    }

    let after = state.get();
    let version = version_string(&after);
    let manifest = render_manifest(base_url, &version);
    write_manifest(paths, &manifest)?;
    register_registry(&paths.installed_manifest())?;
    // 清掉 Office 的功能区校验缓存，避免加载项被旧缓存判定为无效而不再出现
    let cleared = clear_ribbon_validation_cache();
    if cleared > 0 {
        logger::info(format!("已清理 {cleared} 条 Office 功能区校验缓存"));
    }
    // 加载项资源/图标有更新且 Office 未运行时，顺便清理 Office 缓存，确保图标与面板资源刷新
    if changed && !office::any_running() {
        if let Ok(items) = office::clear_addin_cache() {
            logger::info(format!("已清理 {} 项 Office 加载项缓存", items.len()));
        }
    }
    state.update(|s| {
        s.last_install_at = now_iso();
        s.last_install_version = version.clone();
        s.last_port = port;
    });

    let running = office::any_running();
    logger::info(format!(
        "加载项已注册（version={version}, changed={changed}, office_running={running}）"
    ));
    Ok(InstallReport {
        version,
        changed,
        manifest_path: paths.installed_manifest(),
        office_running: running,
    })
}

pub fn registered_manifest_path() -> Option<String> {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    hkcu.open_subkey_with_flags(DEVELOPER_KEY, KEY_READ)
        .ok()
        .and_then(|key| key.get_value::<String, _>(ADDIN_ID).ok())
}

pub fn uninstall() -> Result<(), String> {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    let dev_key = hkcu
        .open_subkey_with_flags(DEVELOPER_KEY, KEY_READ | KEY_WRITE)
        .map_err(|e| format!("打开注册表键失败: {e}"))?;
    // 删除注册值（值名 = manifest Id）
    let _ = dev_key.delete_value(ADDIN_ID);
    // 官方工具可能额外创建以 add-in id 命名的子键，一并清理
    let _ = dev_key.delete_subkey(ADDIN_ID);
    clear_ribbon_validation_cache();
    logger::info("已从当前用户注册表卸载 SchemaAI 加载项");
    Ok(())
}

/// 清理 Office 功能区校验缓存中本加载项的条目。
///
/// Office 会把功能区自定义项的校验结果缓存在
/// `HKCU\Software\Microsoft\Office\16.0\Common\CustomUIValidationCache`，
/// 缓存与当前 manifest 不一致时可能直接跳过加载（表现为功能区没有「AI 助手」组）。
/// 安装/更新加载项时清掉这些条目即可让 Office 重新校验。
pub fn clear_ribbon_validation_cache() -> usize {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    let Ok(key) = hkcu.open_subkey_with_flags(UI_CACHE_KEY, KEY_READ | KEY_WRITE) else {
        return 0;
    };
    let names: Vec<String> = key
        .enum_values()
        .flatten()
        .map(|(name, _)| name)
        .filter(|name| name.contains(ADDIN_ID))
        .collect();
    let mut removed = 0;
    for name in names {
        if key.delete_value(&name).is_ok() {
            removed += 1;
        }
    }
    removed
}

fn read_manifest_version(paths: &Paths) -> Option<String> {
    let text = fs::read_to_string(paths.installed_manifest()).ok()?;
    let start = text.find("<Version>")? + "<Version>".len();
    let end = text[start..].find("</Version>")? + start;
    Some(text[start..end].trim().to_string())
}

/// 已存在的旧版“共享文件夹”可信目录注册（例如早先手工安装的 SchemaAI）。
pub fn legacy_catalogs() -> Vec<Value> {
    let mut found = Vec::new();
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    if let Ok(key) = hkcu.open_subkey_with_flags(CATALOG_KEY, KEY_READ) {
        for name in key.enum_keys().flatten() {
            if let Ok(sub) = key.open_subkey_with_flags(&name, KEY_READ) {
                if let Ok(url) = sub.get_value::<String, _>("Url") {
                    if url.to_ascii_lowercase().contains("schemaai") {
                        found.push(json!({ "guid": name, "url": url }));
                    }
                }
            }
        }
    }
    found
}

pub fn remove_legacy_catalog(guid: &str) -> Result<(), String> {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    hkcu.delete_subkey_all(format!("{CATALOG_KEY}\\{guid}"))
        .map_err(|e| format!("删除旧共享目录注册失败: {e}"))?;
    logger::info(format!("已删除旧共享目录注册: {guid}"));
    Ok(())
}

/// 加载项安装状态（供 API / 桌面端 UI 使用）。
pub fn status(paths: &Paths, state: &StateStore) -> Value {
    let registered = registered_manifest_path();
    let expected = paths.installed_manifest();
    let expected_str = expected.to_string_lossy().to_string();
    let installed = registered
        .as_deref()
        .map(|p| p.eq_ignore_ascii_case(&expected_str) && expected.is_file())
        .unwrap_or(false);
    let st = state.get();
    let running = office::any_running();

    // 当前 manifest 内容是否与本次运行环境一致（端口变化会导致不一致）
    let version = read_manifest_version(paths).unwrap_or_else(|| version_string(&st));

    json!({
        "id": ADDIN_ID,
        "installed": installed,
        "registeredPath": registered.unwrap_or_default(),
        "expectedPath": expected_str,
        "manifestExists": expected.is_file(),
        "manifestVersion": version,
        "assetsVersion": assets::ADDIN_VERSION,
        "assetsToken": assets::asset_token(),
        "lastInstallAt": st.last_install_at,
        "officeRunning": running,
        "restartRequired": installed && running,
        "legacyCatalogs": legacy_catalogs(),
        "developerKey": DEVELOPER_KEY,
    })
}

/// 启动时调用：仅在缺失/内容变化时重新安装，避免无谓的 manifest 版本膨胀。
pub fn ensure_installed(paths: &Paths, state: &StateStore, base_url: &str, port: u16) -> Result<InstallReport, String> {
    let fingerprint = manifest_fingerprint(base_url);
    let st = state.get();
    let registered = registered_manifest_path();
    let expected = paths.installed_manifest();
    let expected_str = expected.to_string_lossy().to_string();
    let needs_install = st.manifest_hash != fingerprint
        || st.version_scheme != "2"
        || !expected.is_file()
        || registered.as_deref() != Some(expected_str.as_str());
    if needs_install {
        install(paths, state, base_url, port)
    } else {
        Ok(InstallReport {
            version: version_string(&st),
            changed: false,
            manifest_path: expected,
            office_running: office::any_running(),
        })
    }
}
