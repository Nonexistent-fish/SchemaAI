//! 本机 HTTPS 证书管理。
//!
//! Office 加载项的 SourceLocation 必须是 HTTPS。这里以「当前用户」身份生成一张
//! 由本机受信任根 CA 签发的 localhost 证书（无需管理员），并导出 PFX 供
//! native-tls（Windows SChannel）加载。

use std::fs;
use std::os::windows::process::CommandExt;
use std::path::Path;
use std::process::Command;

use chrono::{DateTime, Duration, Utc};
use native_tls::{Identity, TlsAcceptor};
use serde_json::Value;
use winreg::enums::HKEY_CURRENT_USER;
use winreg::RegKey;

use crate::assets;
use crate::logger;
use crate::paths::Paths;
use crate::state::StateStore;

const PFX_PASSWORD: &str = "SchemaAI-Local-Key";
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

pub struct CertInfo {
    pub acceptor: TlsAcceptor,
    pub ca_thumbprint: String,
    pub leaf_thumbprint: String,
    pub not_after: String,
}

/// 通过 CryptoAPI 把根 CA 静默写入「当前用户\受信任的根证书颁发机构」。
/// 不使用 certutil / Import-Certificate：它们在部分环境会弹出安全警告对话框并阻塞。
fn trust_root_ca(der: &[u8]) -> Result<(), String> {
    use windows::core::w;
    use windows::Win32::Security::Cryptography::{
        CertAddEncodedCertificateToStore, CertCloseStore, CertOpenSystemStoreW,
        CERT_STORE_ADD_REPLACE_EXISTING, PKCS_7_ASN_ENCODING, X509_ASN_ENCODING,
    };
    unsafe {
        let store = CertOpenSystemStoreW(None, w!("Root"))
            .map_err(|e| format!("打开当前用户根证书存储失败: {e}"))?;
        let encoding = X509_ASN_ENCODING | PKCS_7_ASN_ENCODING;
        let result = CertAddEncodedCertificateToStore(
            Some(store),
            encoding,
            der,
            CERT_STORE_ADD_REPLACE_EXISTING,
            None,
        );
        let _ = CertCloseStore(Some(store), 0);
        result.map_err(|e| format!("导入根证书失败: {e}"))
    }
}

fn read_json_strip_bom(path: &Path) -> Result<Value, String> {
    let bytes = fs::read(path).map_err(|e| format!("读取证书信息失败: {e}"))?;
    let text = String::from_utf8_lossy(&bytes);
    let text = text.trim_start_matches('\u{feff}');
    serde_json::from_str(text).map_err(|e| format!("解析证书信息失败: {e}"))
}

fn is_ca_trusted(thumbprint: &str) -> bool {
    if thumbprint.is_empty() {
        return false;
    }
    let path = format!(
        "SOFTWARE\\Microsoft\\SystemCertificates\\Root\\Certificates\\{}",
        thumbprint.to_ascii_uppercase()
    );
    RegKey::predef(HKEY_CURRENT_USER)
        .open_subkey(path)
        .is_ok()
}

fn parse_not_after(raw: &str) -> Option<DateTime<Utc>> {
    DateTime::parse_from_rfc3339(raw)
        .ok()
        .map(|dt| dt.with_timezone(&Utc))
}

fn cert_is_usable(state: &crate::state::State) -> bool {
    if state.ca_thumbprint.is_empty() || !is_ca_trusted(&state.ca_thumbprint) {
        return false;
    }
    match parse_not_after(&state.cert_not_after) {
        Some(not_after) => not_after > Utc::now() + Duration::days(30),
        None => false,
    }
}

fn run_cert_script(dir: &Path) -> Result<Value, String> {
    let script_path = dir.join("install-cert.ps1");
    // Windows PowerShell 5.1 对无 BOM 的 UTF-8 脚本会按 ANSI 解析，中文注释会导致语法错乱；
    // 这里显式写入 UTF-8 BOM。
    let mut script_bytes = Vec::with_capacity(assets::CERT_SCRIPT.len() + 3);
    script_bytes.extend_from_slice(&[0xEF, 0xBB, 0xBF]);
    script_bytes.extend_from_slice(assets::CERT_SCRIPT.as_bytes());
    fs::write(&script_path, script_bytes).map_err(|e| format!("写入证书脚本失败: {e}"))?;
    let output = Command::new("powershell.exe")
        .args([
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
        ])
        .arg(&script_path)
        .arg("-OutDir")
        .arg(dir)
        .creation_flags(CREATE_NO_WINDOW)
        .output()
        .map_err(|e| format!("执行证书脚本失败: {e}"))?;
    if !output.status.success() {
        logger::error(format!(
            "证书脚本退出码 {:?}: {}",
            output.status.code(),
            String::from_utf8_lossy(&output.stderr)
        ));
    }
    let info_path = dir.join("cert-info.json");
    if !info_path.exists() {
        return Err("证书脚本未生成 cert-info.json".to_string());
    }
    let parsed = read_json_strip_bom(&info_path)?;
    if parsed.get("ok").and_then(Value::as_bool) != Some(true) {
        let err = parsed
            .get("error")
            .and_then(Value::as_str)
            .unwrap_or("未知错误");
        return Err(format!("生成 HTTPS 证书失败: {err}"));
    }
    Ok(parsed)
}

/// 确保本机证书可用：不存在/已过期/根 CA 未被信任时自动重新生成。
pub fn ensure_cert(paths: &Paths, state: &StateStore) -> Result<CertInfo, String> {
    let dir = paths.certs_dir();
    fs::create_dir_all(&dir).map_err(|e| format!("创建证书目录失败: {e}"))?;
    let pfx_path = dir.join("schemaai-localhost.pfx");

    let current = state.get();
    let pfx_exists = pfx_path.exists();
    if !pfx_exists || !cert_is_usable(&current) {
        logger::info("正在生成本机受信任 HTTPS 证书（当前用户，无需管理员）...");
        let _ = fs::remove_file(&pfx_path);
        let _ = fs::remove_file(dir.join("cert-info.json"));
        let parsed = run_cert_script(&dir)?;
        // 静默把根 CA 写入当前用户受信任根存储（CryptoAPI，无对话框）
        let ca_cer = dir.join("schemaai-ca.cer");
        if ca_cer.is_file() {
            let ca_der = fs::read(&ca_cer).map_err(|e| format!("读取根证书失败: {e}"))?;
            trust_root_ca(&ca_der)?;
        }
        let ca_thumb = parsed
            .get("caThumbprint")
            .and_then(Value::as_str)
            .unwrap_or("")
            .to_string();
        let leaf_thumb = parsed
            .get("leafThumbprint")
            .and_then(Value::as_str)
            .unwrap_or("")
            .to_string();
        let not_after = parsed
            .get("notAfter")
            .and_then(Value::as_str)
            .unwrap_or("")
            .to_string();
        state.update(|s| {
            s.ca_thumbprint = ca_thumb.clone();
            s.leaf_thumbprint = leaf_thumb.clone();
            s.cert_not_after = not_after.clone();
        });
        logger::info(format!("HTTPS 证书已生成，有效期至 {not_after}"));
    }

    let pfx_bytes = fs::read(&pfx_path).map_err(|e| format!("读取证书 PFX 失败: {e}"))?;
    let identity = Identity::from_pkcs12(&pfx_bytes, PFX_PASSWORD)
        .map_err(|e| format!("加载证书 PFX 失败: {e}"))?;
    let acceptor = TlsAcceptor::new(identity).map_err(|e| format!("初始化 TLS 失败: {e}"))?;
    let st = state.get();
    Ok(CertInfo {
        acceptor,
        ca_thumbprint: st.ca_thumbprint,
        leaf_thumbprint: st.leaf_thumbprint,
        not_after: st.cert_not_after,
    })
}

/// 证书诊断信息（供桌面端“加载项”页面展示）。
pub fn cert_status(state: &StateStore) -> Value {
    let st = state.get();
    serde_json::json!({
        "caThumbprint": st.ca_thumbprint,
        "leafThumbprint": st.leaf_thumbprint,
        "notAfter": st.cert_not_after,
        "trusted": is_ca_trusted(&st.ca_thumbprint),
    })
}
