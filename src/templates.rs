//! 自定义模板管理：把用户选择的 Office 文档复制到 `data/templates/` 长期保存，
//! 记录到配置 `templates`，并支持打开编辑、保存模板配置、删除与提取缩略图。

use std::io::{Cursor, Read};
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::{Arc, Mutex};
use std::time::{Duration, Instant};

use chrono::Local;
use serde_json::{json, Value};

use crate::http::ServerContext;
use crate::{logger, office, template};

fn templates_dir(ctx: &ServerContext) -> PathBuf {
    ctx.paths.templates_dir()
}

fn resolve_template_file(ctx: &ServerContext, file: &str) -> PathBuf {
    let path = Path::new(file);
    if path.is_absolute() {
        path.to_path_buf()
    } else {
        ctx.paths.data_dir.join(path)
    }
}

fn find_template(ctx: &ServerContext, id: &str) -> Option<Value> {
    ctx.config
        .get()
        .get("templates")
        .and_then(Value::as_array)
        .and_then(|items| {
            items
                .iter()
                .find(|item| item.get("id").and_then(Value::as_str) == Some(id))
                .cloned()
        })
}

struct DefaultTemplate {
    key: &'static str,
    name: &'static str,
    file_name: &'static str,
    app: &'static str,
    bytes: &'static [u8],
}

/// 内置的三个初始模板（随程序发布；首次打开时写到 data/templates/defaults/）
const CREATE_NO_WINDOW: u32 = 0x0800_0000;
const OFFICE_TO_PDF_SCRIPT: &str = include_str!("../resources/office-to-pdf.ps1");
const PDF_TO_THUMB_SCRIPT: &str = include_str!("../resources/pdf-to-thumb.ps1");
static THUMB_LOCK: Mutex<()> = Mutex::new(());

const DEFAULT_TEMPLATES: &[DefaultTemplate] = &[
    DefaultTemplate {
        key: "lesson",
        name: "教案生成",
        file_name: "教案生成.docx",
        app: "word",
        bytes: include_bytes!("../resources/default-templates/lesson.docx"),
    },
    DefaultTemplate {
        key: "log",
        name: "授课日志",
        file_name: "教师授课日志.xlsx",
        app: "excel",
        bytes: include_bytes!("../resources/default-templates/log.xlsx"),
    },
    DefaultTemplate {
        key: "plan",
        name: "授课计划",
        file_name: "授课计划.xlsx",
        app: "excel",
        bytes: include_bytes!("../resources/default-templates/plan.xlsx"),
    },
];

/// 记录最近打开的模板（"default:lesson" / "custom:tpl_xxx"）。
fn record_recent(ctx: &ServerContext, key: &str) -> Result<(), String> {
    let cfg = ctx.config.get();
    let mut list: Vec<String> = cfg
        .pointer("/app/recentTemplates")
        .and_then(Value::as_array)
        .map(|items| {
            items
                .iter()
                .filter_map(Value::as_str)
                .map(|item| item.to_string())
                .collect()
        })
        .unwrap_or_default();
    list.retain(|item| item != key);
    list.insert(0, key.to_string());
    list.truncate(12);
    ctx.config
        .patch(&json!({ "app": { "recentTemplates": list } }))?;
    Ok(())
}

fn remove_recent(ctx: &ServerContext, key: &str) -> Result<(), String> {
    let cfg = ctx.config.get();
    let list: Vec<String> = cfg
        .pointer("/app/recentTemplates")
        .and_then(Value::as_array)
        .map(|items| {
            items
                .iter()
                .filter_map(Value::as_str)
                .filter(|item| *item != key)
                .map(|item| item.to_string())
                .collect()
        })
        .unwrap_or_default();
    ctx.config
        .patch(&json!({ "app": { "recentTemplates": list } }))?;
    Ok(())
}

/// 初始模板覆盖文件（用户修改文件路径后）：key → (路径, app)
fn default_override_entry(ctx: &ServerContext, key: &str) -> Option<(PathBuf, &'static str)> {
    let cfg = ctx.config.get();
    let ov = cfg.pointer(&format!("/app/defaultTemplateOverrides/{key}"))?;
    let file = ov.get("file").and_then(Value::as_str)?;
    let path = resolve_template_file(ctx, file);
    if !path.is_file() {
        return None;
    }
    let app = if ov.get("app").and_then(Value::as_str) == Some("excel") {
        "excel"
    } else {
        "word"
    };
    Some((path, app))
}

/// 初始模板覆盖项原始对象（可能只有 savePath，没有 file）。
fn default_override_raw(ctx: &ServerContext, key: &str) -> Option<serde_json::Map<String, Value>> {
    ctx.config
        .get()
        .pointer(&format!("/app/defaultTemplateOverrides/{key}"))
        .and_then(Value::as_object)
        .cloned()
}

/// 记录当前打开的模板（按 Word / Excel 分开），用于决定生成文件的保存位置。
fn set_active_template(ctx: &ServerContext, app_name: &str, value: Value) -> Result<(), String> {
    let host = if app_name == "excel" { "excel" } else { "word" };
    ctx.config.patch(&json!({
        "app": { "activeTemplates": { host: value }, "openView": Value::Null }
    }))?;
    Ok(())
}

/// 初始模板对应的加载项功能页：教案生成 → 教案生成页；授课日志/授课计划 → 对应 Excel 页。
fn default_template_view(key: &str) -> Option<&'static str> {
    match key {
        "lesson" => Some("view-main"),
        "log" => Some("view-excel-main"),
        "plan" => Some("view-excel-plan"),
        _ => None,
    }
}

fn clear_active_template(ctx: &ServerContext, host: &str) -> Result<(), String> {
    let host = if host == "excel" { "excel" } else { "word" };
    ctx.config
        .patch(&json!({ "app": { "activeTemplates": { host: Value::Null } } }))?;
    Ok(())
}

/// 替换模板文件导致 Word/Excel 归属变化时，同步活动模板记录。
fn sync_active_template_app(ctx: &ServerContext, kind: &str, key: &str, id: &str, new_app: &str, name: &str) {
    let cfg = ctx.config.get();
    let mut patch = serde_json::Map::new();
    for host in ["word", "excel"] {
        let Some(active) = cfg.pointer(&format!("/app/activeTemplates/{host}")) else { continue };
        if !active.is_object() {
            continue;
        }
        let a_kind = active.get("kind").and_then(Value::as_str).unwrap_or("");
        let a_key = active.get("key").and_then(Value::as_str).unwrap_or("");
        let a_id = active.get("id").and_then(Value::as_str).unwrap_or("");
        let matched = (kind == "default" && a_kind == "default" && a_key == key)
            || (kind == "custom" && a_kind == "custom" && a_id == id);
        if matched && host != new_app {
            patch.insert(host.to_string(), Value::Null);
            patch.insert(
                new_app.to_string(),
                json!({ "kind": kind, "key": key, "id": id, "name": name }),
            );
        }
    }
    if !patch.is_empty() {
        let _ = ctx
            .config
            .patch(&json!({ "app": { "activeTemplates": Value::Object(patch) } }));
    }
}

fn default_save_display(ctx: &ServerContext) -> String {
    let configured = ctx.config.get()["savePath"].as_str().unwrap_or("").trim().to_string();
    if configured.is_empty() {
        ctx.paths.default_save_dir().display().to_string()
    } else {
        configured
    }
}

/// 取得初始模板当前应使用的文件：优先用户替换的覆盖文件，否则写出内置副本。
fn ensure_default_file(
    ctx: &ServerContext,
    key: &str,
) -> Result<(PathBuf, &'static str, bool), String> {
    let tpl = DEFAULT_TEMPLATES
        .iter()
        .find(|item| item.key == key)
        .ok_or_else(|| "未知的初始模板".to_string())?;
    if let Some((path, app)) = default_override_entry(ctx, key) {
        return Ok((path, app, true));
    }
    let dir = templates_dir(ctx).join("defaults");
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建默认模板目录失败: {e}"))?;
    let dest = dir.join(tpl.file_name);
    if !dest.is_file() {
        std::fs::write(&dest, tpl.bytes).map_err(|e| format!("写出初始模板失败: {e}"))?;
        logger::info(format!("已写出内置模板: {} → {}", tpl.name, dest.display()));
    }
    Ok((dest, tpl.app, false))
}

fn same_file(a: &Path, b: &Path) -> bool {
    if a == b {
        return true;
    }
    match (std::fs::canonicalize(a), std::fs::canonicalize(b)) {
        (Ok(x), Ok(y)) => x == y,
        _ => false,
    }
}

/// 打开内置初始模板（写入本地副本后按正常模式打开，不进入配置页）。
pub fn open_default(ctx: &Arc<ServerContext>, key: &str) -> Result<Value, String> {
    let tpl = DEFAULT_TEMPLATES
        .iter()
        .find(|item| item.key == key)
        .ok_or_else(|| "未知的初始模板".to_string())?;
    let (dest, app, _) = ensure_default_file(ctx, key)?;
    set_editing(ctx, Value::Null)?;
    record_recent(ctx, &format!("default:{key}"))?;
    set_active_template(
        ctx,
        app,
        json!({ "kind": "default", "key": key, "name": tpl.name }),
    )?;
    if let Some(view) = default_template_view(key) {
        ctx.config
            .patch(&json!({ "app": { "openView": view } }))?;
    }
    logger::info(format!("打开初始模板: {} → {}", tpl.name, dest.display()));
    launch_prepared(ctx, &dest, app)?;
    Ok(json!({ "ok": true, "key": key, "path": dest.display().to_string() }))
}

/// 查询模板当前文件路径（供「修改模板文件路径」弹窗回填）。
pub fn file_info(
    ctx: &Arc<ServerContext>,
    kind: &str,
    key: &str,
    id: &str,
) -> Result<Value, String> {
    if kind == "default" {
        let tpl = DEFAULT_TEMPLATES
            .iter()
            .find(|item| item.key == key)
            .ok_or_else(|| "未知的初始模板".to_string())?;
        let (path, app, overridden) = ensure_default_file(ctx, key)?;
        let save_path = default_override_raw(ctx, key)
            .and_then(|obj| obj.get("savePath").and_then(Value::as_str).map(|s| s.to_string()))
            .unwrap_or_default();
        Ok(json!({
            "ok": true, "kind": "default", "key": key, "name": tpl.name,
            "app": app, "path": path.display().to_string(), "overridden": overridden,
            "savePath": save_path, "defaultSavePath": default_save_display(ctx)
        }))
    } else {
        let entry = find_template(ctx, id).ok_or_else(|| "模板不存在".to_string())?;
        let file = entry.get("file").and_then(Value::as_str).unwrap_or("");
        let path = resolve_template_file(ctx, file);
        if !path.is_file() {
            return Err(format!("模板文件不存在：{}", path.display()));
        }
        let save_path = entry
            .get("savePath")
            .and_then(Value::as_str)
            .unwrap_or("")
            .to_string();
        Ok(json!({
            "ok": true, "kind": "custom", "id": id,
            "name": entry.get("name").cloned().unwrap_or(json!("自定义模板")),
            "app": entry.get("app").and_then(Value::as_str).unwrap_or("word"),
            "path": path.display().to_string(),
            "savePath": save_path, "defaultSavePath": default_save_display(ctx)
        }))
    }
}

/// 解析并校验用户选择的源文件，返回（新扩展名, 应用类型, 是否需要旧格式转换）。
fn prepare_source(ctx: &ServerContext, src: &Path) -> Result<(String, &'static str, bool), String> {
    let raw_ext = src
        .extension()
        .map(|value| value.to_string_lossy().to_ascii_lowercase())
        .unwrap_or_default();
    match raw_ext.as_str() {
        "docx" => Ok(("docx".to_string(), "word", false)),
        "xlsx" => Ok(("xlsx".to_string(), "excel", false)),
        "doc" | "xls" => {
            if !crate::legacy::auto_convert_enabled(&ctx.config.get()) {
                return Err("当前已关闭「自动转换旧格式」：请先在「设置 → 通用」中开启，或先将文件另存为 .docx / .xlsx 后再导入".to_string());
            }
            if raw_ext == "xls" {
                Ok(("xlsx".to_string(), "excel", true))
            } else {
                Ok(("docx".to_string(), "word", true))
            }
        }
        "ppt" | "pptx" => Err("模板目前仅支持 Word / Excel 文档（.docx / .xlsx）".to_string()),
        _ => Err("仅支持 .docx / .xlsx（以及可自动转换的 .doc / .xls）文件".to_string()),
    }
}

fn remove_with_backup(path: &Path) {
    let _ = std::fs::remove_file(path);
    if let Some(name) = path.file_name().and_then(|value| value.to_str()) {
        let _ = std::fs::remove_file(path.with_file_name(format!("{name}.bak")));
    }
}

/// 编辑模板：可同时修改模板文件路径与生成文件的保存位置（留空则用默认保存位置）。
/// - source 为空或与当前文件相同 → 不替换文件
/// - save_path 为 Some("") → 清除模板专属保存位置（回到默认）；None → 保持不变
pub fn update_file(
    ctx: &Arc<ServerContext>,
    kind: &str,
    key: &str,
    id: &str,
    source: &str,
    save_path: Option<&str>,
) -> Result<Value, String> {
    let source_trim = source.trim();
    let src_opt: Option<PathBuf> = if source_trim.is_empty() {
        None
    } else {
        Some(PathBuf::from(source_trim))
    };
    if let Some(src) = &src_opt {
        if !src.is_file() {
            return Err(format!("文件不存在：{}", src.display()));
        }
    }
    let save_override: Option<String> = save_path.map(|value| {
        value
            .trim()
            .trim_matches(|c| c == '"' || c == '\'' || c == '“' || c == '”')
            .trim()
            .to_string()
    });
    if let Some(sp) = &save_override {
        if !sp.is_empty() {
            let candidate = PathBuf::from(sp);
            if candidate.is_file() {
                return Err("生成文件保存位置应为文件夹路径，请重新选择".to_string());
            }
        }
    }

    if kind == "default" {
        let tpl = DEFAULT_TEMPLATES
            .iter()
            .find(|item| item.key == key)
            .ok_or_else(|| "未知的初始模板".to_string())?;
        let (current, current_app, _) = ensure_default_file(ctx, key)?;
        let file_changed = match &src_opt {
            Some(src) => !same_file(src, &current),
            None => false,
        };
        let mut entry = default_override_raw(ctx, key).unwrap_or_default();
        let mut final_path = current.clone();
        let mut final_app = current_app;
        if file_changed {
            let src = src_opt.as_ref().unwrap();
            let (extension, app_name, needs_convert) = prepare_source(ctx, src)?;
            let stem = sanitize_stem(
                &src.file_stem()
                    .map(|value| value.to_string_lossy().to_string())
                    .unwrap_or_else(|| "模板".to_string()),
            );
            let dir = templates_dir(ctx).join("defaults");
            std::fs::create_dir_all(&dir).map_err(|e| format!("创建默认模板目录失败: {e}"))?;
            let dest = dir.join(format!("{key}_{stem}.{extension}"));
            if !same_file(src, &dest) {
                let _ = std::fs::remove_file(&dest);
                if needs_convert {
                    crate::legacy::convert_file(&ctx.paths, src, &dest)?;
                } else {
                    std::fs::copy(src, &dest).map_err(|e| format!("复制模板文件失败: {e}"))?;
                }
            }
            if let Some(old_rel) = entry.get("file").and_then(Value::as_str) {
                let old_path = resolve_template_file(ctx, old_rel);
                if !same_file(&old_path, &dest) {
                    remove_with_backup(&old_path);
                }
            }
            let rel = format!(
                "templates/defaults/{}",
                dest.file_name()
                    .map(|v| v.to_string_lossy().to_string())
                    .unwrap_or_default()
            );
            entry.insert("file".to_string(), json!(rel));
            entry.insert("app".to_string(), json!(app_name));
            final_path = dest;
            final_app = app_name;
            logger::info(format!(
                "已更新初始模板文件: {} → {} (源文件: {}{})",
                tpl.name,
                final_path.display(),
                src.display(),
                if needs_convert { "，已自动转换旧格式" } else { "" }
            ));
        }

        if file_changed {
            try_generate_thumb(ctx, &final_path, &default_thumb_file(ctx, key));
        }

        // 保存位置：Some("") 清除；Some(non-empty) 设置；None 保持
        let mut clear_save = false;
        if let Some(sp) = &save_override {
            if sp.is_empty() {
                clear_save = entry.contains_key("savePath");
                entry.remove("savePath");
            } else {
                entry.insert("savePath".to_string(), json!(sp));
            }
        }
        let has_file = entry
            .get("file")
            .and_then(Value::as_str)
            .map(|value| !value.is_empty())
            .unwrap_or(false);
        let has_save = entry
            .get("savePath")
            .and_then(Value::as_str)
            .map(|value| !value.is_empty())
            .unwrap_or(false);
        if has_file || has_save {
            let mut patch_entry = entry.clone();
            if clear_save {
                patch_entry.insert("savePath".to_string(), Value::Null);
            }
            ctx.config.patch(&json!({
                "app": { "defaultTemplateOverrides": { key: patch_entry } }
            }))?;
        } else {
            ctx.config.patch(&json!({
                "app": { "defaultTemplateOverrides": { key: Value::Null } }
            }))?;
        }
        if file_changed {
            sync_active_template_app(ctx, "default", key, "", final_app, tpl.name);
        }
        let effective_save = if has_save {
            entry.get("savePath").and_then(Value::as_str).unwrap_or("").to_string()
        } else {
            String::new()
        };
        Ok(json!({
            "ok": true, "kind": "default", "key": key, "app": final_app,
            "path": final_path.display().to_string(),
            "savePath": effective_save,
            "defaultSavePath": default_save_display(ctx)
        }))
    } else {
        let entry = find_template(ctx, id).ok_or_else(|| "模板不存在".to_string())?;
        let old_file = entry.get("file").and_then(Value::as_str).unwrap_or("").to_string();
        let old_path = resolve_template_file(ctx, &old_file);
        let name = entry.get("name").and_then(Value::as_str).unwrap_or("自定义模板").to_string();
        let old_app = entry.get("app").and_then(Value::as_str).unwrap_or("word");
        let mut final_app: &'static str = if old_app == "excel" { "excel" } else { "word" };
        let mut final_path = old_path.clone();
        let mut new_rel = old_file.clone();
        let file_changed = match &src_opt {
            Some(src) => !same_file(src, &old_path),
            None => false,
        };
        if file_changed {
            let src = src_opt.as_ref().unwrap();
            let (extension, app_name, needs_convert) = prepare_source(ctx, src)?;
            let stem = sanitize_stem(
                &src.file_stem()
                    .map(|value| value.to_string_lossy().to_string())
                    .unwrap_or_else(|| "模板".to_string()),
            );
            let dir = templates_dir(ctx);
            std::fs::create_dir_all(&dir).map_err(|e| format!("创建模板目录失败: {e}"))?;
            let dest = dir.join(format!("{id}_{stem}.{extension}"));
            if !same_file(src, &dest) {
                let _ = std::fs::remove_file(&dest);
                if needs_convert {
                    crate::legacy::convert_file(&ctx.paths, src, &dest)?;
                } else {
                    std::fs::copy(src, &dest).map_err(|e| format!("复制模板文件失败: {e}"))?;
                }
            }
            if !old_file.is_empty() && !same_file(&old_path, &dest) {
                remove_with_backup(&old_path);
            }
            new_rel = format!(
                "templates/{}",
                dest.file_name()
                    .map(|v| v.to_string_lossy().to_string())
                    .unwrap_or_default()
            );
            final_path = dest;
            final_app = app_name;
            logger::info(format!(
                "已更新自定义模板文件: {} → {} (源文件: {}{})",
                name,
                final_path.display(),
                src.display(),
                if needs_convert { "，已自动转换旧格式" } else { "" }
            ));
        }
        if file_changed {
            try_generate_thumb(ctx, &final_path, &custom_thumb_file(ctx, id));
        }
        let mut templates = ctx
            .config
            .get()
            .get("templates")
            .and_then(Value::as_array)
            .cloned()
            .unwrap_or_default();
        for item in templates.iter_mut() {
            let Some(obj) = item.as_object_mut() else { continue };
            if obj.get("id").and_then(Value::as_str) != Some(id) {
                continue;
            }
            if file_changed {
                obj.insert("file".to_string(), Value::String(new_rel.clone()));
                obj.insert("app".to_string(), Value::String(final_app.to_string()));
            }
            if let Some(sp) = &save_override {
                if sp.is_empty() {
                    obj.remove("savePath");
                } else {
                    obj.insert("savePath".to_string(), json!(sp));
                }
            }
        }
        ctx.config.patch(&json!({ "templates": templates }))?;
        if file_changed {
            sync_active_template_app(ctx, "custom", "", id, final_app, &name);
        }
        let save_value = save_override.unwrap_or_else(|| {
            find_template(ctx, id)
                .and_then(|item| item.get("savePath").and_then(Value::as_str).map(|s| s.to_string()))
                .unwrap_or_default()
        });
        Ok(json!({
            "ok": true, "kind": "custom", "id": id, "app": final_app,
            "path": final_path.display().to_string(),
            "savePath": save_value,
            "defaultSavePath": default_save_display(ctx)
        }))
    }
}

fn thumbs_dir(ctx: &ServerContext) -> PathBuf {
    templates_dir(ctx).join("thumbs")
}

fn custom_thumb_file(ctx: &ServerContext, id: &str) -> PathBuf {
    thumbs_dir(ctx).join(format!("{id}.png"))
}

fn default_thumb_file(ctx: &ServerContext, key: &str) -> PathBuf {
    thumbs_dir(ctx).join(format!("default_{key}.png"))
}

fn run_ps_script(
    script: &Path,
    args: &[(&str, String)],
    timeout: Duration,
) -> Result<String, String> {
    let mut cmd = Command::new("powershell.exe");
    cmd.args(["-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-File"])
        .arg(script);
    for (key, value) in args {
        cmd.arg(key).arg(value);
    }
    let mut child = cmd
        .creation_flags(CREATE_NO_WINDOW)
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .map_err(|e| format!("启动 PowerShell 失败: {e}"))?;
    let started = Instant::now();
    loop {
        match child.try_wait() {
            Ok(Some(_)) => break,
            Ok(None) => {
                if started.elapsed() > timeout {
                    let _ = child.kill();
                    let _ = child.wait();
                    return Err("生成缩略图超时".to_string());
                }
                std::thread::sleep(Duration::from_millis(150));
            }
            Err(error) => {
                let _ = child.kill();
                return Err(format!("等待缩略图脚本失败: {error}"));
            }
        }
    }
    let output = child
        .wait_with_output()
        .map_err(|e| format!("读取缩略图脚本输出失败: {e}"))?;
    let stdout = String::from_utf8_lossy(&output.stdout).trim().to_string();
    let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
    if output.status.success() {
        Ok(stdout)
    } else {
        Err(if !stdout.is_empty() { stdout } else { stderr })
    }
}

/// 软件自行生成模板缩略图：Office 导出首屏 PDF → 渲染为 A4 白底 PNG（600×849）。
/// 始终基于源文件副本操作，避免与 Word/Excel 已打开文件冲突。
fn generate_thumbnail(ctx: &ServerContext, src: &Path, out_png: &Path) -> Result<(), String> {
    let _guard = THUMB_LOCK.lock().unwrap_or_else(|e| e.into_inner());
    let ext = src
        .extension()
        .map(|value| value.to_string_lossy().to_ascii_lowercase())
        .unwrap_or_default();
    if !["docx", "doc", "xlsx", "xls"].contains(&ext.as_str()) {
        return Err(format!("不支持生成缩略图的文件类型: {ext}"));
    }
    if !src.is_file() {
        return Err(format!("模板文件不存在：{}", src.display()));
    }
    let temp = ctx.paths.data_dir.join("temp");
    std::fs::create_dir_all(&temp).map_err(|e| format!("创建临时目录失败: {e}"))?;
    let stamp = Local::now().format("%Y%m%d%H%M%S%3f");
    let copy = temp.join(format!("thumb-src-{stamp}.{ext}"));
    let pdf = temp.join(format!("thumb-{stamp}.pdf"));
    if let Some(parent) = out_png.parent() {
        std::fs::create_dir_all(parent).map_err(|e| format!("创建缩略图目录失败: {e}"))?;
    }
    std::fs::copy(src, &copy).map_err(|e| format!("复制模板副本失败: {e}"))?;
    let script1 = temp.join("office-to-pdf.ps1");
    let script2 = temp.join("pdf-to-thumb.ps1");
    std::fs::write(&script1, OFFICE_TO_PDF_SCRIPT).map_err(|e| e.to_string())?;
    std::fs::write(&script2, PDF_TO_THUMB_SCRIPT).map_err(|e| e.to_string())?;
    let _ = std::fs::remove_file(&pdf);
    let result = (|| -> Result<(), String> {
        run_ps_script(
            &script1,
            &[
                ("-Src", copy.to_string_lossy().to_string()),
                ("-Pdf", pdf.to_string_lossy().to_string()),
            ],
            Duration::from_secs(75),
        )?;
        if !pdf.is_file() {
            return Err("Office 未能导出 PDF".to_string());
        }
        run_ps_script(
            &script2,
            &[
                ("-Pdf", pdf.to_string_lossy().to_string()),
                ("-Out", out_png.to_string_lossy().to_string()),
                ("-Width", "900".to_string()),
            ],
            Duration::from_secs(45),
        )?;
        let ok = std::fs::metadata(out_png)
            .map(|meta| meta.len() > 0)
            .unwrap_or(false);
        if ok {
            Ok(())
        } else {
            Err("未生成缩略图文件".to_string())
        }
    })();
    let _ = std::fs::remove_file(&copy);
    let _ = std::fs::remove_file(&pdf);
    result
}

fn try_generate_thumb(ctx: &ServerContext, src: &Path, out_png: &Path) -> bool {
    match generate_thumbnail(ctx, src, out_png) {
        Ok(()) => {
            logger::info(format!("已生成模板缩略图: {}", out_png.display()));
            true
        }
        Err(error) => {
            logger::warn(format!("生成模板缩略图失败: {error}"));
            false
        }
    }
}

fn thumb_is_stale(src: &Path, thumb: &Path) -> bool {
    if !thumb.is_file() {
        return true;
    }
    let src_time = std::fs::metadata(src).and_then(|m| m.modified()).ok();
    let thumb_time = std::fs::metadata(thumb).and_then(|m| m.modified()).ok();
    match (src_time, thumb_time) {
        (Some(s), Some(t)) => t < s,
        _ => false,
    }
}

fn thumb_or_embedded(src: &Path, thumb: &Path) -> Result<(String, Vec<u8>), String> {
    if thumb.is_file() && !thumb_is_stale(src, thumb) {
        let data = std::fs::read(thumb).map_err(|e| format!("读取缩略图失败: {e}"))?;
        if !data.is_empty() {
            return Ok(("image/png".to_string(), data));
        }
    }
    embedded_thumbnail(src)
}

fn sanitize_stem(raw: &str) -> String {
    let mut out = String::new();
    for ch in raw.chars() {
        if ch.is_control() || "/\\:*?\"<>|".contains(ch) {
            continue;
        }
        out.push(ch);
    }
    let trimmed = out.trim().trim_matches('.').to_string();
    if trimmed.is_empty() {
        "模板".to_string()
    } else if trimmed.chars().count() > 60 {
        trimmed.chars().take(60).collect()
    } else {
        trimmed
    }
}

fn launch_prepared(ctx: &ServerContext, file_path: &Path, app_name: &str) -> Result<(), String> {
    let app = office::OfficeApp::from_str(app_name).ok_or_else(|| "未知的 Office 应用".to_string())?;
    let prepared = match app {
        office::OfficeApp::Word => template::ensure_word_addin_document(file_path, &ctx.state),
        office::OfficeApp::Excel => template::ensure_excel_addin_document(file_path, &ctx.state),
    };
    let launch_path = match prepared {
        Ok(path) => path,
        Err(error) => {
            logger::warn(format!("注入加载项引用失败，按原文档打开: {error}"));
            file_path.to_path_buf()
        }
    };
    office::launch(app, Some(&launch_path))?;
    Ok(())
}

fn set_editing(ctx: &ServerContext, editing: Value) -> Result<(), String> {
    ctx.config
        .patch(&json!({ "app": { "templateEditing": editing } }))?;
    Ok(())
}

/// 把用户选择的 Office 文件复制进模板目录，保存到配置，并打开进入编辑页面。
/// `custom_name` 为新建模板时填写的名称；留空则使用文件名。
pub fn create_from_source(
    ctx: &Arc<ServerContext>,
    source: &str,
    custom_name: Option<&str>,
) -> Result<Value, String> {
    let src = PathBuf::from(source.trim());
    if !src.is_file() {
        return Err(format!("文件不存在：{}", src.display()));
    }
    let raw_ext = src
        .extension()
        .map(|value| value.to_string_lossy().to_ascii_lowercase())
        .unwrap_or_default();
    let (extension, app_name): (&str, &str) = match raw_ext.as_str() {
        "docx" => ("docx", "word"),
        "xlsx" => ("xlsx", "excel"),
        "doc" | "xls" => {
            if !crate::legacy::auto_convert_enabled(&ctx.config.get()) {
                return Err("当前已关闭「自动转换旧格式」：请先在「设置 → 通用」中开启，或先将文件另存为 .docx / .xlsx 后再导入".to_string());
            }
            if raw_ext == "xls" { ("xlsx", "excel") } else { ("docx", "word") }
        }
        "ppt" | "pptx" => {
            return Err("模板目前仅支持 Word / Excel 文档（.docx / .xlsx）".to_string());
        }
        _ => {
            return Err("仅支持 .docx / .xlsx（以及可自动转换的 .doc / .xls）文件作为自定义模板".to_string());
        }
    };
    let needs_convert = raw_ext == "doc" || raw_ext == "xls";
    let stem = src
        .file_stem()
        .map(|value| value.to_string_lossy().to_string())
        .unwrap_or_else(|| "自定义模板".to_string());
    let custom_name = custom_name
        .map(|value| value.trim().to_string())
        .filter(|value| !value.is_empty());
    let display_name = custom_name.clone().unwrap_or_else(|| stem.clone());
    let display_name: String = if display_name.chars().count() > 80 {
        display_name.chars().take(80).collect()
    } else {
        display_name
    };
    let file_stem = sanitize_stem(&display_name);

    let dir = templates_dir(ctx);
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建模板目录失败: {e}"))?;
    let now = Local::now();
    let id = format!("tpl_{}", now.format("%Y%m%d%H%M%S%3f"));
    let file_name = format!("{id}_{file_stem}.{extension}");
    let dest = dir.join(&file_name);
    if needs_convert {
        crate::legacy::convert_file(&ctx.paths, &src, &dest)
            .map_err(|e| format!("旧格式自动转换失败：{e}"))?;
    } else {
        std::fs::copy(&src, &dest).map_err(|e| format!("复制模板文件失败: {e}"))?;
    }

    let relative_file = format!("templates/{file_name}");
    try_generate_thumb(ctx, &dest, &custom_thumb_file(ctx, &id));
    let entry = json!({
        "id": id,
        "name": display_name,
        "app": app_name,
        "kind": "custom",
        "file": relative_file,
        "savePath": "",
        "config": Value::Null,
        "createdAt": now.to_rfc3339(),
    });

    let mut templates = ctx
        .config
        .get()
        .get("templates")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    templates.push(entry.clone());
    ctx.config.patch(&json!({
        "templates": templates,
        "app": { "templateEditing": {
            "id": entry["id"], "app": app_name, "name": display_name, "data": Value::Null, "mode": "edit"
        } }
    }))?;

    record_recent(ctx, &format!("custom:{id}"))?;
    set_active_template(
        ctx,
        app_name,
        json!({ "kind": "custom", "id": id, "name": display_name }),
    )?;
    logger::info(format!(
        "已创建自定义模板: {} → {} (源文件: {}{})",
        display_name,
        dest.display(),
        src.display(),
        if needs_convert { "，已自动转换旧格式" } else { "" }
    ));
    launch_prepared(ctx, &dest, app_name)?;
    Ok(json!({ "ok": true, "template": entry }))
}

/// 打开已保存的自定义模板进入编辑页面。
pub fn open_edit(ctx: &Arc<ServerContext>, id: &str) -> Result<Value, String> {
    let entry = find_template(ctx, id).ok_or_else(|| "模板不存在".to_string())?;
    let file = entry.get("file").and_then(Value::as_str).unwrap_or("");
    let app_name = entry.get("app").and_then(Value::as_str).unwrap_or("word");
    let name = entry.get("name").and_then(Value::as_str).unwrap_or("自定义模板");
    let path = resolve_template_file(ctx, file);
    if !path.is_file() {
        return Err(format!("模板文件不存在：{}", path.display()));
    }
    let data = entry.get("config").cloned().unwrap_or(Value::Null);
    set_editing(
        ctx,
        json!({ "id": id, "app": app_name, "name": name, "data": data, "mode": "use" }),
    )?;
    record_recent(ctx, &format!("custom:{id}"))?;
    set_active_template(
        ctx,
        app_name,
        json!({ "kind": "custom", "id": id, "name": name }),
    )?;
    logger::info(format!("打开自定义模板编辑: {name} → {}", path.display()));
    launch_prepared(ctx, &path, app_name)?;
    Ok(json!({ "ok": true, "template": entry }))
}

/// 保存加载项生成的模板配置到对应模板。
pub fn save_config(ctx: &Arc<ServerContext>, id: &str, data: &Value) -> Result<Value, String> {
    let cfg = ctx.config.get();
    let mut templates = cfg
        .get("templates")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let mut found = false;
    let title = data
        .get("title")
        .and_then(Value::as_str)
        .map(|s| s.trim().to_string())
        .unwrap_or_default();
    let mut thumb_path: Option<PathBuf> = None;
    for item in templates.iter_mut() {
        let Some(obj) = item.as_object_mut() else { continue };
        if obj.get("id").and_then(Value::as_str) != Some(id) {
            continue;
        }
        found = true;
        let file = obj.get("file").and_then(Value::as_str).unwrap_or("").to_string();
        if !file.is_empty() {
            thumb_path = Some(resolve_template_file(ctx, &file));
        }
        obj.insert("config".to_string(), data.clone());
        if !title.is_empty() {
            obj.insert("name".to_string(), Value::String(title.clone()));
        }
    }
    if !found {
        return Err("模板不存在".to_string());
    }
    // 保存配置前刷新缩略图（AI 识别/编辑后文档已保存），保证列表缩略图同步
    if let Some(path) = thumb_path {
        if path.is_file() {
            try_generate_thumb(ctx, &path, &custom_thumb_file(ctx, id));
        }
    }
    ctx.config.patch(&json!({
        "templates": templates,
        "customTemplateData": data,
    }))?;
    Ok(json!({ "ok": true }))
}

/// 删除自定义模板及本地保存的文件。
pub fn delete(ctx: &Arc<ServerContext>, id: &str) -> Result<Value, String> {
    let cfg = ctx.config.get();
    let mut templates = cfg
        .get("templates")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let mut removed: Option<Value> = None;
    templates.retain(|item| {
        let matched = item.get("id").and_then(Value::as_str) == Some(id);
        if matched {
            removed = Some(item.clone());
        }
        !matched
    });
    let Some(entry) = removed else {
        return Err("模板不存在".to_string());
    };
    let mut cleanup_paths: Vec<PathBuf> = Vec::new();
    if let Some(file) = entry.get("file").and_then(Value::as_str) {
        let path = resolve_template_file(ctx, file);
        if let Some(name) = path.file_name().and_then(|value| value.to_str()) {
            cleanup_paths.push(path.with_file_name(format!("{name}.bak")));
        }
        cleanup_paths.push(path);
    }
    cleanup_paths.push(custom_thumb_file(ctx, id));
    for path in &cleanup_paths {
        if path.is_file() {
            let _ = std::fs::remove_file(path);
        }
    }
    if cleanup_paths.iter().any(|path| path.exists()) {
        // Word/Excel 仍打开文档时文件被占用：后台重试，释放后删除
        let retry_paths = cleanup_paths.clone();
        std::thread::spawn(move || {
            for _ in 0..150 {
                if retry_paths.iter().all(|path| !path.exists()) {
                    break;
                }
                std::thread::sleep(Duration::from_secs(3));
                for path in &retry_paths {
                    if path.is_file() {
                        let _ = std::fs::remove_file(path);
                    }
                }
            }
        });
    }
    ctx.config.patch(&json!({ "templates": templates }))?;
    let _ = remove_recent(ctx, &format!("custom:{id}"));
    let editing_id = cfg
        .get("app")
        .and_then(|app| app.get("templateEditing"))
        .and_then(|editing| editing.get("id"))
        .and_then(Value::as_str)
        .unwrap_or("");
    if editing_id == id {
        let _ = set_editing(ctx, Value::Null);
    }
    for host in ["word", "excel"] {
        let active_id = cfg
            .pointer(&format!("/app/activeTemplates/{host}/id"))
            .and_then(Value::as_str)
            .unwrap_or("");
        if active_id == id {
            let _ = clear_active_template(ctx, host);
        }
    }
    Ok(json!({ "ok": true }))
}

/// 清理模板目录中已不在配置里的残留文件（含删除时被 Office 占用、稍后才释放的文件与锁文件）。
pub fn cleanup_orphan_files(paths: &crate::paths::Paths, config: &crate::config::ConfigStore) {
    let dir = paths.templates_dir();
    if !dir.is_dir() {
        return;
    }
    let cfg = config.get();
    let mut allowed: std::collections::HashSet<String> = std::collections::HashSet::new();
    if let Some(items) = cfg.get("templates").and_then(Value::as_array) {
        for item in items {
            if let Some(file) = item.get("file").and_then(Value::as_str) {
                if let Some(name) = Path::new(file).file_name().and_then(|value| value.to_str()) {
                    allowed.insert(name.to_string());
                    allowed.insert(format!("{name}.bak"));
                }
            }
            if let Some(id) = item.get("id").and_then(Value::as_str) {
                allowed.insert(format!("thumbs/{id}.png"));
            }
        }
    }
    if let Some(overrides) = cfg
        .pointer("/app/defaultTemplateOverrides")
        .and_then(Value::as_object)
    {
        for (key, entry) in overrides {
            if let Some(file) = entry.get("file").and_then(Value::as_str) {
                if let Some(name) = Path::new(file).file_name().and_then(|value| value.to_str()) {
                    allowed.insert(format!("defaults/{name}"));
                    allowed.insert(format!("defaults/{name}.bak"));
                }
            }
            allowed.insert(format!("thumbs/default_{key}.png"));
        }
    }
    if let Ok(entries) = std::fs::read_dir(&dir) {
        for entry in entries.flatten() {
            let path = entry.path();
            if path.is_dir() {
                continue;
            }
            let Some(name) = path.file_name().and_then(|value| value.to_str()).map(|s| s.to_string()) else {
                continue;
            };
            if allowed.contains(&name) {
                continue;
            }
            if std::fs::remove_file(&path).is_err() {
                logger::warn(format!("清理模板残留文件失败（可能被占用）: {}", path.display()));
            }
        }
    }
    let thumbs = dir.join("thumbs");
    if let Ok(entries) = std::fs::read_dir(&thumbs) {
        for entry in entries.flatten() {
            let path = entry.path();
            if path.is_dir() {
                continue;
            }
            let Some(name) = path.file_name().and_then(|value| value.to_str()) else { continue };
            if !allowed.contains(&format!("thumbs/{name}")) {
                let _ = std::fs::remove_file(&path);
            }
        }
    }
}

/// 加载项读取编辑会话后确认清除。
pub fn edit_ack(ctx: &Arc<ServerContext>) -> Result<Value, String> {
    ctx.config.patch(&json!({
        "app": { "templateEditing": Value::Null, "openView": Value::Null }
    }))?;
    Ok(json!({ "ok": true }))
}

/// 从 Office 文档包中提取缩略图（docProps/thumbnail.*）。
fn embedded_thumbnail(path: &Path) -> Result<(String, Vec<u8>), String> {
    let bytes = std::fs::read(path).map_err(|e| format!("读取模板失败: {e}"))?;
    let mut archive =
        zip::ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("解析模板失败: {e}"))?;
    let mut candidates: Vec<String> = Vec::new();
    for index in 0..archive.len() {
        if let Ok(item) = archive.by_index(index) {
            let name = item.name().to_string();
            let lower = name.to_ascii_lowercase();
            if lower.starts_with("docprops/thumbnail") {
                candidates.push(name);
            }
        }
    }
    // 优先 jpeg / png
    candidates.sort_by_key(|name| {
        let lower = name.to_ascii_lowercase();
        if lower.ends_with(".jpeg") || lower.ends_with(".jpg") {
            0
        } else if lower.ends_with(".png") {
            1
        } else {
            2
        }
    });
    for name in candidates {
        let mut data = Vec::new();
        let mut item = archive
            .by_name(&name)
            .map_err(|e| format!("读取缩略图失败: {e}"))?;
        item.read_to_end(&mut data)
            .map_err(|e| format!("读取缩略图失败: {e}"))?;
        let lower = name.to_ascii_lowercase();
        let mime = if lower.ends_with(".png") {
            "image/png"
        } else if lower.ends_with(".jpeg") || lower.ends_with(".jpg") {
            "image/jpeg"
        } else {
            continue;
        };
        if !data.is_empty() && data.len() > 512 {
            return Ok((mime.to_string(), data));
        }
    }
    Err("模板没有内嵌缩略图".to_string())
}

/// 自定义模板缩略图：优先软件自动截图生成的缩略图，缺失/过期时自动生成，失败再回退内嵌缩略图。
pub fn thumbnail(ctx: &Arc<ServerContext>, id: &str) -> Result<(String, Vec<u8>), String> {
    let entry = find_template(ctx, id).ok_or_else(|| "模板不存在".to_string())?;
    let file = entry.get("file").and_then(Value::as_str).unwrap_or("");
    let path = resolve_template_file(ctx, file);
    if !path.is_file() {
        return Err(format!("模板文件不存在：{}", path.display()));
    }
    let thumb = custom_thumb_file(ctx, id);
    if thumb_is_stale(&path, &thumb) {
        try_generate_thumb(ctx, &path, &thumb);
    }
    thumb_or_embedded(&path, &thumb)
}

/// 初始模板被替换后的缩略图（未替换时前端使用内置 A4 静态缩略图）。
pub fn thumbnail_default(ctx: &Arc<ServerContext>, key: &str) -> Result<(String, Vec<u8>), String> {
    let Some((path, _)) = default_override_entry(ctx, key) else {
        return Err("初始模板未替换文件".to_string());
    };
    let thumb = default_thumb_file(ctx, key);
    if thumb_is_stale(&path, &thumb) {
        try_generate_thumb(ctx, &path, &thumb);
    }
    thumb_or_embedded(&path, &thumb)
}
