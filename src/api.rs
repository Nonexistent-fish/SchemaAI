//! 桌面端本机 API：配置读写、加载项安装、Office 协同、文件保存与系统对话框。

use std::path::PathBuf;
use std::sync::Arc;

use base64::Engine;
use serde::Deserialize;
use serde_json::{json, Value};

use crate::addin;
use crate::http::{ApiOutcome, AppCommand, Request, Response, ServerContext};
use crate::office::{self, OfficeApp};
use crate::state::now_iso;
use crate::{events, logger, tls, winui};

pub fn handle(ctx: &Arc<ServerContext>, req: &Request) -> ApiOutcome {
    let result = dispatch(ctx, req);
    match result {
        Ok(outcome) => outcome,
        Err(err) => {
            logger::warn(format!("API {} {} 失败: {err}", req.method, req.path));
            ApiOutcome::Response(Response::error(500, err))
        }
    }
}

fn dispatch(ctx: &Arc<ServerContext>, req: &Request) -> Result<ApiOutcome, String> {
    let method = req.method.as_str();
    match (method, req.path.as_str()) {
        ("GET", "/api/health") => Ok(json_out(health(ctx))),
        ("GET", "/api/ping") => Ok(json_out(json!({ "ok": true, "rev": ctx.config.rev() }))),

        ("GET", "/api/config") => Ok(json_out(json!({
            "ok": true,
            "rev": ctx.config.rev(),
            "config": ctx.config.get(),
        }))),
        ("POST", "/api/config") | ("PATCH", "/api/config") => {
            let body = req.json_body()?;
            let patch = body.get("config").cloned().unwrap_or(body);
            let config = ctx.config.patch(&patch)?;
            Ok(json_out(json!({
                "ok": true,
                "rev": ctx.config.rev(),
                "config": config,
            })))
        }
        ("POST", "/api/config/replace") => {
            let body = req.json_body()?;
            let next = body.get("config").cloned().unwrap_or(body);
            let config = ctx.config.replace(next)?;
            Ok(json_out(json!({
                "ok": true,
                "rev": ctx.config.rev(),
                "config": config,
            })))
        }
        ("GET", "/api/events") => Ok(ApiOutcome::Events(events::subscribe())),

        ("GET", "/api/addin/status") => Ok(json_out(addin_status(ctx))),
        ("GET", "/api/addin/diagnostics") => Ok(json_out(diagnostics(ctx))),
        ("POST", "/api/addin/install") => {
            let report = addin::install(
                &ctx.paths,
                &ctx.state,
                &ctx.base_url,
                ctx.port,
            )?;
            events::publish(json!({ "type": "addin", "action": "install" }));
            Ok(json_out(json!({
                "ok": true,
                "version": report.version,
                "changed": report.changed,
                "manifestPath": report.manifest_path.display().to_string(),
                "officeRunning": report.office_running,
                "restartRequired": report.office_running,
            })))
        }
        ("POST", "/api/addin/uninstall") => {
            addin::uninstall()?;
            events::publish(json!({ "type": "addin", "action": "uninstall" }));
            Ok(json_out(json!({ "ok": true, "restartRequired": office::any_running() })))
        }
        ("POST", "/api/addin/clear-cache") => {
            let cleared = office::clear_addin_cache()?;
            let ui_cleared = addin::clear_ribbon_validation_cache();
            Ok(json_out(json!({
                "ok": true,
                "cleared": cleared,
                "uiCacheCleared": ui_cleared,
            })))
        }
        ("POST", "/api/addin/legacy/remove") => {
            let body = req.json_body()?;
            let guid = body
                .get("guid")
                .and_then(Value::as_str)
                .ok_or_else(|| "缺少 guid".to_string())?;
            addin::remove_legacy_catalog(guid)?;
            Ok(json_out(json!({ "ok": true })))
        }

        ("GET", "/api/office/status") => Ok(json_out(json!({
            "ok": true,
            "office": office::status(),
        }))),
        ("POST", "/api/office/launch") => {
            let body = req.json_body()?;
            let app_name = body.get("app").and_then(Value::as_str).unwrap_or("word");
            let app = OfficeApp::from_str(app_name).ok_or_else(|| "未知的 Office 应用".to_string())?;
            let document = body
                .get("document")
                .and_then(Value::as_str)
                .filter(|s| !s.trim().is_empty())
                .map(PathBuf::from);
            let exe = office::launch(app, document.as_deref())?;
            Ok(json_out(json!({
                "ok": true,
                "app": app_name,
                "exe": exe.display().to_string(),
            })))
        }
        ("POST", "/api/office/close") => {
            let body = req.json_body()?;
            let app_name = body.get("app").and_then(Value::as_str).unwrap_or("word");
            let app = OfficeApp::from_str(app_name).ok_or_else(|| "未知的 Office 应用".to_string())?;
            office::close(app)?;
            Ok(json_out(json!({ "ok": true })))
        }
        ("POST", "/api/office/new-document") => {
            let body = req.json_body()?;
            let app_name = body.get("app").and_then(Value::as_str).unwrap_or("word");
            let kind = crate::template::OfficeDocumentKind::from_str(app_name)
                .ok_or_else(|| "未知的 Office 应用".to_string())?;
            let doc = crate::template::create_working_document(&ctx.paths, &ctx.state, kind)?;
            let app = OfficeApp::from_str(app_name).ok_or_else(|| "未知的 Office 应用".to_string())?;
            let host = if app == OfficeApp::Excel { "excel" } else { "word" };
            let mut active_patch = serde_json::Map::new();
            active_patch.insert(host.to_string(), Value::Null);
            let _ = ctx.config.patch(&json!({
                "app": { "templateEditing": Value::Null, "activeTemplates": Value::Object(active_patch), "openView": Value::Null }
            }));
            office::launch(app, Some(&doc))?;
            Ok(json_out(json!({
                "ok": true,
                "app": app_name,
                "document": doc.display().to_string(),
            })))
        }
        ("POST", "/api/office/open") => {
            let body = req.json_body()?;
            let app_name = body.get("app").and_then(Value::as_str).unwrap_or("word");
            let app = OfficeApp::from_str(app_name).ok_or_else(|| "未知的 Office 应用".to_string())?;
            let path = body
                .get("path")
                .and_then(Value::as_str)
                .map(sanitize_user_path)
                .unwrap_or_default();
            if !path.is_empty() {
                let mut target = PathBuf::from(&path);
                if !target.is_file() {
                    return Err(format!("文件不存在：{path}"));
                }
                // 旧版 Office 格式：按设置自动转换为新格式后再打开
                if crate::legacy::is_legacy_path(&target)
                    && crate::legacy::auto_convert_enabled(&ctx.config.get())
                {
                    match crate::legacy::convert_for_open(&ctx.paths, &target) {
                        Ok(converted) => {
                            logger::info(format!(
                                "旧格式已自动转换后打开: {} → {}",
                                target.display(),
                                converted.display()
                            ));
                            target = converted;
                        }
                        Err(error) => {
                            logger::warn(format!("旧格式自动转换失败，按原文件打开: {error}"));
                        }
                    }
                }
                // 清理可能残留的模板编辑会话，避免普通文档误进入模板配置页；
                // 同时清除该宿主的活动模板记录（普通文档保存回默认保存位置）
                let host = if app == OfficeApp::Excel { "excel" } else { "word" };
                let mut active_patch = serde_json::Map::new();
                active_patch.insert(host.to_string(), Value::Null);
                let _ = ctx.config.patch(&json!({
                    "app": { "templateEditing": Value::Null, "activeTemplates": Value::Object(active_patch), "openView": Value::Null }
                }));
                // Word / Excel 文档：确保内嵌加载项引用，这样打开后任务窗格会自动展开
                let prepared_result = match app {
                    OfficeApp::Word => crate::template::ensure_word_addin_document(&target, &ctx.state),
                    OfficeApp::Excel => crate::template::ensure_excel_addin_document(&target, &ctx.state),
                };
                let launch_target = match prepared_result {
                    Ok(prepared) => prepared,
                    Err(error) => {
                        crate::logger::warn(format!("注入加载项引用失败，按原文档打开: {error}"));
                        target.clone()
                    }
                };
                office::launch(app, Some(&launch_target))?;
                let config_key = if app == OfficeApp::Word {
                    "lastWordPath"
                } else {
                    "lastExcelPath"
                };
                let list_key = if app == OfficeApp::Word {
                    "wordPaths"
                } else {
                    "excelPaths"
                };
                let cfg = ctx.config.get();
                let app_cfg = cfg.get("app").cloned().unwrap_or(json!({}));
                let mut recent: Vec<String> = app_cfg
                    .get(list_key)
                    .and_then(Value::as_array)
                    .map(|items| {
                        items
                            .iter()
                            .filter_map(Value::as_str)
                            .map(|item| item.to_string())
                            .collect()
                    })
                    .unwrap_or_default();
                recent.retain(|item| item != &path);
                recent.insert(0, path.clone());
                recent.truncate(3);
                let mut app_patch = serde_json::Map::new();
                app_patch.insert(config_key.to_string(), Value::String(path.clone()));
                app_patch.insert(list_key.to_string(), json!(recent));
                ctx.config
                    .patch(&json!({ "app": Value::Object(app_patch) }))?;
                return Ok(json_out(json!({
                    "ok": true,
                    "mode": "file",
                    "app": app_name,
                    "path": target.display().to_string(),
                })));
            }
            let kind = crate::template::OfficeDocumentKind::from_str(app_name)
                .ok_or_else(|| "未知的 Office 应用".to_string())?;
            let doc = crate::template::create_working_document(&ctx.paths, &ctx.state, kind)?;
            office::launch(app, Some(&doc))?;
            Ok(json_out(json!({
                "ok": true,
                "mode": "new",
                "app": app_name,
                "document": doc.display().to_string(),
            })))
        }
        ("POST", "/api/ai/test") => {
            let body = req.json_body().unwrap_or(json!({}));
            let cfg = ctx.config.get();
            let url = body
                .get("url")
                .and_then(Value::as_str)
                .map(|s| s.to_string())
                .unwrap_or_else(|| cfg["url"].as_str().unwrap_or("").to_string());
            let model = body
                .get("model")
                .and_then(Value::as_str)
                .map(|s| s.to_string())
                .unwrap_or_else(|| cfg["model"].as_str().unwrap_or("").to_string());
            let key = body
                .get("key")
                .and_then(Value::as_str)
                .map(|s| s.to_string())
                .unwrap_or_else(|| cfg["key"].as_str().unwrap_or("").to_string());
            let result = crate::ai::test_connection(&url, &model, &key);
            Ok(json_out(result))
        }
        ("POST", "/api/ai/chat") => {
            let body = req.json_body()?;
            let cfg = ctx.config.get();
            let url = body
                .get("url")
                .and_then(Value::as_str)
                .map(|s| s.to_string())
                .unwrap_or_else(|| cfg["url"].as_str().unwrap_or("").to_string());
            let model = body
                .get("model")
                .and_then(Value::as_str)
                .map(|s| s.to_string())
                .unwrap_or_else(|| cfg["model"].as_str().unwrap_or("").to_string());
            let key = body
                .get("key")
                .and_then(Value::as_str)
                .map(|s| s.to_string())
                .unwrap_or_else(|| cfg["key"].as_str().unwrap_or("").to_string());
            let messages = body
                .get("messages")
                .cloned()
                .unwrap_or_else(|| json!([{ "role": "user", "content": "ping" }]));
            let temperature = body
                .get("temperature")
                .and_then(Value::as_f64)
                .unwrap_or(0.6);
            let max_tokens = body
                .get("max_tokens")
                .and_then(Value::as_u64)
                .unwrap_or(16384);
            let timeout_secs = body
                .get("timeoutSecs")
                .and_then(Value::as_u64)
                .unwrap_or(90);
            let (value, latency) = crate::ai::chat_with_latency_timeout(
                &url,
                &model,
                &key,
                &messages,
                temperature,
                max_tokens,
                timeout_secs,
            )?;
            Ok(json_out(json!({
                "ok": true,
                "latencyMs": latency,
                "data": value,
            })))
        }
        ("GET", "/api/recent-files") => Ok(json_out(recent_files(ctx))),
        ("POST", "/api/images/search") => {
            let body = req.json_body()?;
            let query = body
                .get("query")
                .and_then(Value::as_str)
                .unwrap_or("")
                .to_string();
            let count = body
                .get("count")
                .and_then(Value::as_u64)
                .unwrap_or(2) as usize;
            let cfg = ctx.config.get();
            let search_url = cfg["searchUrl"].as_str().unwrap_or("");
            let search_key = cfg["searchKey"].as_str().unwrap_or("");
            Ok(json_out(crate::images::search_images(
                &query,
                count,
                search_url,
                search_key,
            )))
        }

        ("POST", "/api/save-file") => save_file(ctx, req),
        ("POST", "/api/dialog/file") => {
            let body = req.json_body().unwrap_or(json!({}));
            let default_dir = body
                .get("defaultPath")
                .and_then(Value::as_str)
                .filter(|s| !s.trim().is_empty())
                .map(PathBuf::from)
                .or_else(|| Some(ctx.paths.documents_dir()));
            let picked = winui::pick_office_file("选择模板文件", default_dir.as_deref());
            Ok(json_out(json!({
                "ok": true,
                "path": picked.map(|p| p.display().to_string()),
            })))
        }
        ("POST", "/api/client-log") => {
            let body = req.json_body().unwrap_or(json!({}));
            let message = body
                .get("message")
                .and_then(Value::as_str)
                .unwrap_or("")
                .trim()
                .to_string();
            if !message.is_empty() {
                let level = body.get("level").and_then(Value::as_str).unwrap_or("info");
                if level == "error" {
                    logger::warn(format!("[加载项] {message}"));
                } else {
                    logger::info(format!("[加载项] {message}"));
                }
            }
            Ok(json_out(json!({ "ok": true })))
        }
        ("POST", "/api/templates/create") => {
            let body = req.json_body()?;
            let source = body
                .get("path")
                .and_then(Value::as_str)
                .ok_or_else(|| "缺少文件路径".to_string())?;
            let name = body.get("name").and_then(Value::as_str);
            let result = crate::templates::create_from_source(ctx, source, name)?;
            events::publish(json!({ "type": "config" }));
            Ok(json_out(result))
        }
        ("GET", "/api/templates/file-info") => {
            let kind = req
                .query
                .get("kind")
                .map(|value| value.trim().to_string())
                .unwrap_or_default();
            let key = req
                .query
                .get("key")
                .map(|value| value.trim().to_string())
                .unwrap_or_default();
            let id = req
                .query
                .get("id")
                .map(|value| value.trim().to_string())
                .unwrap_or_default();
            let result = crate::templates::file_info(ctx, &kind, &key, &id)?;
            Ok(json_out(result))
        }
        ("POST", "/api/templates/update-file") => {
            let body = req.json_body()?;
            let kind = body.get("kind").and_then(Value::as_str).unwrap_or("custom");
            let key = body.get("key").and_then(Value::as_str).unwrap_or("");
            let id = body.get("id").and_then(Value::as_str).unwrap_or("");
            let path = body.get("path").and_then(Value::as_str).unwrap_or("");
            let save_path = body.get("savePath").and_then(Value::as_str).map(|value| value.to_string());
            let result = crate::templates::update_file(ctx, kind, key, id, path, save_path.as_deref())?;
            events::publish(json!({ "type": "config" }));
            Ok(json_out(result))
        }
        ("POST", "/api/templates/open-default") => {
            let body = req.json_body()?;
            let key = body
                .get("key")
                .and_then(Value::as_str)
                .ok_or_else(|| "缺少模板 key".to_string())?;
            let result = crate::templates::open_default(ctx, key)?;
            events::publish(json!({ "type": "config" }));
            Ok(json_out(result))
        }
        ("POST", "/api/templates/open") => {
            let body = req.json_body()?;
            let id = body
                .get("id")
                .and_then(Value::as_str)
                .ok_or_else(|| "缺少模板 id".to_string())?;
            let result = crate::templates::open_edit(ctx, id)?;
            events::publish(json!({ "type": "config" }));
            Ok(json_out(result))
        }
        ("POST", "/api/templates/save") => {
            let body = req.json_body()?;
            let id = body
                .get("id")
                .and_then(Value::as_str)
                .ok_or_else(|| "缺少模板 id".to_string())?;
            let data = body.get("data").cloned().unwrap_or(Value::Null);
            let result = crate::templates::save_config(ctx, id, &data)?;
            events::publish(json!({ "type": "config" }));
            Ok(json_out(result))
        }
        ("POST", "/api/templates/delete") => {
            let body = req.json_body()?;
            let id = body
                .get("id")
                .and_then(Value::as_str)
                .ok_or_else(|| "缺少模板 id".to_string())?;
            let result = crate::templates::delete(ctx, id)?;
            events::publish(json!({ "type": "config" }));
            Ok(json_out(result))
        }
        ("POST", "/api/templates/edit-ack") => {
            let result = crate::templates::edit_ack(ctx)?;
            Ok(json_out(result))
        }
        ("GET", "/api/templates/thumb") => {
            let (mime, data) = if let Some(key) = req.query.get("default") {
                crate::templates::thumbnail_default(ctx, key.trim())?
            } else {
                let id = req
                    .query
                    .get("id")
                    .map(|value| value.trim().to_string())
                    .unwrap_or_default();
                crate::templates::thumbnail(ctx, &id)?
            };
            Ok(ApiOutcome::Response(
                Response::bytes(&mime, &data).with_header("Cache-Control", "no-cache"),
            ))
        }
        ("POST", "/api/dialog/folder") => {
            let body = req.json_body()?;
            let default_path = body
                .get("defaultPath")
                .and_then(Value::as_str)
                .map(PathBuf::from)
                .or_else(|| {
                    let configured = ctx.config.get()["savePath"].as_str().unwrap_or("").trim().to_string();
                    if configured.is_empty() {
                        Some(ctx.paths.default_save_dir())
                    } else {
                        Some(PathBuf::from(configured))
                    }
                });
            let picked = winui::pick_folder("选择默认保存位置", default_path.as_deref());
            Ok(json_out(json!({ "ok": true, "path": picked.map(|p| p.display().to_string()) })))
        }
        ("POST", "/api/open-path") => {
            let body = req.json_body()?;
            let configured = ctx.config.get()["savePath"].as_str().unwrap_or("").trim().to_string();
            let path = body
                .get("path")
                .and_then(Value::as_str)
                .filter(|s| !s.trim().is_empty())
                .map(PathBuf::from)
                .unwrap_or_else(|| {
                    if configured.is_empty() {
                        ctx.paths.default_save_dir()
                    } else {
                        PathBuf::from(configured)
                    }
                });
            if !path.exists() {
                std::fs::create_dir_all(&path).map_err(|e| format!("目录不存在且无法创建: {e}"))?;
            }
            winui::open_path(&path)?;
            Ok(json_out(json!({ "ok": true, "path": path.display().to_string() })))
        }
        ("POST", "/api/open-url") => {
            let body = req.json_body()?;
            let url = body
                .get("url")
                .and_then(Value::as_str)
                .filter(|s| s.starts_with("http://") || s.starts_with("https://"))
                .ok_or_else(|| "缺少合法的 url".to_string())?;
            winui::open_url(url)?;
            Ok(json_out(json!({ "ok": true })))
        }

        ("POST", "/api/app/focus") => {
            let body = req.json_body().unwrap_or(json!({}));
            let page = body
                .get("page")
                .and_then(Value::as_str)
                .filter(|p| !p.trim().is_empty());
            match page {
                Some(page) => {
                    let url = format!("{}/app/index.html?page={}", ctx.base_url, page);
                    (ctx.proxy)(AppCommand::Navigate(url));
                }
                None => (ctx.proxy)(AppCommand::Focus),
            }
            Ok(json_out(json!({ "ok": true })))
        }
        ("POST", "/api/app/quit") => {
            (ctx.proxy)(AppCommand::Quit);
            Ok(json_out(json!({ "ok": true })))
        }
        ("POST", "/api/app/autostart") => {
            let body = req.json_body()?;
            let enabled = body.get("enabled").and_then(Value::as_bool).unwrap_or(false);
            winui::set_autostart(enabled)?;
            ctx.config.patch(&json!({ "app": { "autoStart": enabled } }))?;
            Ok(json_out(json!({ "ok": true, "enabled": enabled })))
        }
        ("POST", "/api/app/shortcut") => {
            let created = winui::create_shortcuts()?;
            Ok(json_out(json!({
                "ok": true,
                "paths": created.iter().map(|p| p.display().to_string()).collect::<Vec<_>>(),
            })))
        }
        ("POST", "/api/app/remove-integration") => {
            addin::uninstall()?;
            winui::set_autostart(false)?;
            winui::remove_shortcuts()?;
            let _ = ctx.config.patch(&json!({ "app": { "autoStart": false } }));
            events::publish(json!({ "type": "addin", "action": "uninstall" }));
            Ok(json_out(json!({ "ok": true })))
        }
        ("GET", "/api/app/info") => {
            let exe = std::env::current_exe()
                .map(|p| p.display().to_string())
                .unwrap_or_default();
            Ok(json_out(json!({
                "ok": true,
                "version": env!("CARGO_PKG_VERSION"),
                "exe": exe,
                "exeDir": ctx.paths.exe_dir.display().to_string(),
                "portable": ctx.paths.portable,
                "dataDir": ctx.paths.data_dir.display().to_string(),
                "logDir": ctx.paths.log_dir().display().to_string(),
                "documentsDir": ctx.paths.documents_dir().display().to_string(),
                "saveDir": save_dir(ctx).display().to_string(),
                "autostart": winui::autostart_enabled(),
            })))
        }

        _ => Err(format!("未知接口: {} {}", req.method, req.path)),
    }
}

fn json_out(value: Value) -> ApiOutcome {
    ApiOutcome::Response(Response::json(&value))
}

/// 清洗用户输入的文件路径：去掉首尾空白与复制时自带的成对引号。
fn sanitize_user_path(raw: &str) -> String {
    let mut text = raw.trim().to_string();
    loop {
        let before = text.clone();
        text = text
            .trim_matches(|c: char| {
                c == '"' || c == '\'' || c == '“' || c == '”' || c == '‘' || c == '’' || c.is_whitespace()
            })
            .to_string();
        if text == before {
            break;
        }
    }
    text
}

fn save_dir(ctx: &ServerContext) -> PathBuf {
    let configured = ctx.config.get()["savePath"].as_str().unwrap_or("").trim().to_string();
    if configured.is_empty() {
        ctx.paths.default_save_dir()
    } else {
        PathBuf::from(configured)
    }
}

/// 当前活动模板（按宿主）配置的专属保存位置；未配置时返回空串。
fn active_template_save_path(cfg: &Value, host: &str) -> String {
    let Some(active) = cfg.pointer(&format!("/app/activeTemplates/{host}")) else {
        return String::new();
    };
    if !active.is_object() {
        return String::new();
    }
    let kind = active.get("kind").and_then(Value::as_str).unwrap_or("");
    if kind == "default" {
        let key = active.get("key").and_then(Value::as_str).unwrap_or("");
        if !key.is_empty() {
            if let Some(sp) = cfg
                .pointer(&format!("/app/defaultTemplateOverrides/{key}/savePath"))
                .and_then(Value::as_str)
            {
                let sp = sp.trim();
                if !sp.is_empty() {
                    return sp.to_string();
                }
            }
        }
    } else if kind == "custom" {
        let id = active.get("id").and_then(Value::as_str).unwrap_or("");
        if !id.is_empty() {
            if let Some(items) = cfg.get("templates").and_then(Value::as_array) {
                for item in items {
                    if item.get("id").and_then(Value::as_str) == Some(id) {
                        let sp = item.get("savePath").and_then(Value::as_str).unwrap_or("").trim();
                        if !sp.is_empty() {
                            return sp.to_string();
                        }
                    }
                }
            }
        }
    }
    String::new()
}

/// 按宿主解析保存目录：模板专属保存位置（非空）> 设置里的默认保存位置 > 系统默认输出目录。
fn save_dir_for_host(ctx: &ServerContext, host: &str) -> PathBuf {
    let cfg = ctx.config.get();
    let template_save = active_template_save_path(&cfg, host);
    if !template_save.is_empty() {
        return PathBuf::from(template_save);
    }
    let configured = cfg["savePath"].as_str().unwrap_or("").trim().to_string();
    if configured.is_empty() {
        ctx.paths.default_save_dir()
    } else {
        PathBuf::from(configured)
    }
}

/// 最近生成 / 保存的 Office 文件（概览页列表）。
fn recent_files(ctx: &ServerContext) -> Value {
    use std::time::UNIX_EPOCH;

    let mut entries: Vec<(PathBuf, u64, u64)> = Vec::new();
    let mut dirs: Vec<PathBuf> = vec![ctx.paths.documents_dir()];
    let configured = ctx.config.get()["savePath"].as_str().unwrap_or("").trim().to_string();
    let save_dir = if configured.is_empty() {
        ctx.paths.default_save_dir()
    } else {
        PathBuf::from(configured)
    };
    if save_dir != ctx.paths.documents_dir() {
        dirs.push(save_dir);
    }
    // 模板专属保存位置也纳入最近文件
    let cfg_snapshot = ctx.config.get();
    if let Some(overrides) = cfg_snapshot
        .pointer("/app/defaultTemplateOverrides")
        .and_then(Value::as_object)
    {
        for value in overrides.values() {
            if let Some(sp) = value.get("savePath").and_then(Value::as_str).map(str::trim).filter(|s| !s.is_empty()) {
                dirs.push(PathBuf::from(sp));
            }
        }
    }
    if let Some(items) = cfg_snapshot.get("templates").and_then(Value::as_array) {
        for item in items {
            if let Some(sp) = item.get("savePath").and_then(Value::as_str).map(str::trim).filter(|s| !s.is_empty()) {
                dirs.push(PathBuf::from(sp));
            }
        }
    }
    dirs.sort();
    dirs.dedup();

    for dir in dirs {
        let Ok(read_dir) = std::fs::read_dir(&dir) else { continue };
        for entry in read_dir.flatten() {
            let path = entry.path();
            if !path.is_file() {
                continue;
            }
            let ext = path
                .extension()
                .map(|value| value.to_string_lossy().to_ascii_lowercase())
                .unwrap_or_default();
            if !["docx", "doc", "xlsx", "xls", "pptx", "pdf"].contains(&ext.as_str()) {
                continue;
            }
            // 跳过 Office 临时锁文件 / 隐藏文件
            let file_name = path
                .file_name()
                .map(|value| value.to_string_lossy().to_string())
                .unwrap_or_default();
            if file_name.starts_with("~$") || file_name.starts_with('.') {
                continue;
            }
            let Ok(metadata) = entry.metadata() else { continue };
            let modified = metadata
                .modified()
                .ok()
                .and_then(|time| time.duration_since(UNIX_EPOCH).ok())
                .map(|duration| duration.as_secs())
                .unwrap_or(0);
            entries.push((path, modified, metadata.len()));
        }
    }
    entries.sort_by(|a, b| b.1.cmp(&a.1));
    entries.dedup_by(|a, b| a.0 == b.0);

    let items: Vec<Value> = entries
        .into_iter()
        .take(20)
        .map(|(path, modified, size)| {
            let ext = path
                .extension()
                .map(|value| value.to_string_lossy().to_ascii_lowercase())
                .unwrap_or_default();
            let app = match ext.as_str() {
                "docx" | "doc" => "word",
                "xlsx" | "xls" => "excel",
                _ => "",
            };
            let name = path
                .file_name()
                .map(|value| value.to_string_lossy().to_string())
                .unwrap_or_default();
            let modified_label = chrono::DateTime::from_timestamp(modified as i64, 0)
                .map(|time| time.with_timezone(&chrono::Local).format("%m-%d %H:%M").to_string())
                .unwrap_or_default();
            json!({
                "name": name,
                "path": path.display().to_string(),
                "dir": path.parent().map(|p| p.display().to_string()).unwrap_or_default(),
                "ext": ext,
                "app": app,
                "size": size,
                "modified": modified,
                "modifiedLabel": modified_label,
            })
        })
        .collect();

    json!({ "ok": true, "files": items })
}

fn health(ctx: &Arc<ServerContext>) -> Value {
    let addin_status = addin::status(&ctx.paths, &ctx.state);
    json!({
        "ok": true,
        "app": {
            "version": env!("CARGO_PKG_VERSION"),
            "pid": std::process::id(),
        },
        "server": crate::http::server_summary(ctx),
        "office": office::status(),
        "addin": addin_status,
        "cert": tls::cert_status(&ctx.state),
        "time": now_iso(),
    })
}

fn addin_status(ctx: &Arc<ServerContext>) -> Value {
    json!({
        "ok": true,
        "server": {
            "baseUrl": ctx.base_url,
            "port": ctx.port,
            "protocol": ctx.protocol,
            "tls": ctx.tls_ok,
        },
        "addin": addin::status(&ctx.paths, &ctx.state),
        "office": office::status(),
    })
}

fn diagnostics(ctx: &Arc<ServerContext>) -> Value {
    json!({
        "ok": true,
        "server": crate::http::server_summary(ctx),
        "addin": addin::status(&ctx.paths, &ctx.state),
        "cert": tls::cert_status(&ctx.state),
        "office": office::status(),
        "paths": {
            "dataDir": ctx.paths.data_dir.display().to_string(),
            "manifest": ctx.paths.installed_manifest().display().to_string(),
            "logDir": ctx.paths.log_dir().display().to_string(),
            "saveDir": save_dir(ctx).display().to_string(),
        },
        "configFile": ctx.paths.config_file().display().to_string(),
    })
}

#[derive(Deserialize)]
struct SaveFileRequest {
    #[serde(rename = "fileName")]
    file_name: String,
    #[serde(default)]
    base64: String,
}

fn sanitize_file_name(raw: &str, fallback: &str) -> String {
    let trimmed = raw.trim();
    let mut name: String = trimmed
        .chars()
        .map(|c| match c {
            '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*' => '_',
            c if (c as u32) < 0x20 => '_',
            c => c,
        })
        .collect();
    if name.is_empty() {
        name = fallback.to_string();
    }
    if name.chars().count() > 180 {
        name = name.chars().take(180).collect();
    }
    name
}

fn unique_path(dir: &std::path::Path, file_name: &str) -> PathBuf {
    let path = dir.join(file_name);
    if !path.exists() {
        return path;
    }
    let stem = path.file_stem().map(|s| s.to_string_lossy().to_string()).unwrap_or_default();
    let ext = path.extension().map(|s| s.to_string_lossy().to_string()).unwrap_or_default();
    for index in 1..1000 {
        let candidate = if ext.is_empty() {
            dir.join(format!("{stem} ({index})"))
        } else {
            dir.join(format!("{stem} ({index}).{ext}"))
        };
        if !candidate.exists() {
            return candidate;
        }
    }
    path
}

fn save_file(ctx: &Arc<ServerContext>, req: &Request) -> Result<ApiOutcome, String> {
    let body: Value = req.json_body()?;
    let parsed: SaveFileRequest = serde_json::from_value(body).map_err(|e| format!("保存请求参数错误: {e}"))?;
    if parsed.base64.is_empty() {
        return Err("文件内容为空".to_string());
    }
    let bytes = base64::engine::general_purpose::STANDARD
        .decode(parsed.base64.as_bytes())
        .map_err(|e| format!("文件内容解码失败: {e}"))?;
    let lower_name = parsed.file_name.to_ascii_lowercase();
    let host = if lower_name.ends_with(".xlsx") || lower_name.ends_with(".xls") {
        "excel"
    } else {
        "word"
    };
    let dir = save_dir_for_host(ctx, host);
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建保存目录失败: {e}"))?;

    let default_name = format!("SchemaAI-{}.docx", chrono::Local::now().format("%Y%m%d-%H%M%S"));
    let file_name = sanitize_file_name(&parsed.file_name, &default_name);
    let target = unique_path(&dir, &file_name);
    std::fs::write(&target, &bytes).map_err(|e| format!("写入文件失败: {e}"))?;
    logger::info(format!(
        "加载项文件已保存: {} ({} 字节)",
        target.display(),
        bytes.len()
    ));
    Ok(json_out(json!({
        "ok": true,
        "path": target.display().to_string(),
        "dir": dir.display().to_string(),
    })))
}
