//! SchemaAI 桌面端（Rust + WebView2）
//!
//! 职责：
//! 1. 自动把 Office 加载项安装到当前用户（写入 manifest + HKCU 注册表）；
//! 2. 以本机 HTTPS 服务托管 Office 加载项页面与配置 API；
//! 3. 提供与加载项统一设计语言的桌面端设置界面（用户设置 / 课程表 / AI 设置）；
//! 4. 与加载项双向同步配置，并实现“保存到本地目录”等协同能力。

#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod addin;
mod ai;
mod api;
mod assets;
mod config;
mod events;
mod http;
mod images;
mod legacy;
mod logger;
mod office;
mod paths;
mod state;
mod template;
mod templates;
mod tls;
mod winui;

use std::sync::Arc;

use serde_json::json;
use tao::dpi::LogicalSize;
use tao::event::{Event, WindowEvent};
use tao::event_loop::{ControlFlow, EventLoopBuilder};
use tao::window::{Icon, WindowBuilder};
use wry::{WebContext, WebViewBuilder};

/// 应用图标（由彩色铅笔小图标生成的 256×256 RGBA 数据）
const ICON_RGBA: &[u8] = include_bytes!("../resources/icon_rgba.bin");
const ICON_SIZE: u32 = 256;

fn main() {
    let paths = paths::Paths::new();
    let _ = paths.ensure_dirs();
    logger::init(&paths.log_dir());

    // 捕获线程 panic：记录日志并隔离，避免整个桌面端进程退出
    std::panic::set_hook(Box::new(|info| {
        let location = info
            .location()
            .map(|location| format!("{}:{}:{}", location.file(), location.line(), location.column()))
            .unwrap_or_default();
        logger::error(format!("线程发生异常（已隔离）: {location} {info}"));
    }));

    let args: Vec<String> = std::env::args().collect();
    if args.iter().any(|a| a == "--version" || a == "-V") {
        println!("SchemaAI Desktop {}", env!("CARGO_PKG_VERSION"));
        return;
    }
    let diagnostics = args.iter().any(|a| a == "--diagnostics");
    let serve_only = args.iter().any(|a| a == "--serve");
    // 开发/验收辅助：直接在 WebView2 中打开 Office 加载项页面（无需 Office）
    let preview_addin = args.iter().any(|a| a == "--preview-addin");
    let serve_seconds = args
        .iter()
        .position(|a| a == "--serve-seconds")
        .and_then(|index| args.get(index + 1))
        .and_then(|value| value.parse::<u64>().ok())
        .unwrap_or(0);

    logger::info("================ SchemaAI 桌面端启动 ================");
    logger::info(format!("程序版本: {}", env!("CARGO_PKG_VERSION")));

    if !diagnostics && !winui::acquire_single_instance() {
        logger::warn("检测到已有实例在运行，尝试唤起窗口");
        winui::focus_existing_window();
        return;
    }

    let config = config::ConfigStore::load(paths.config_file());
    let state = state::StateStore::load(paths.state_file());
    // 清理模板目录中已不在配置里的残留文件（例如加载项删除模板时仍被 Office 占用的文件）
    templates::cleanup_orphan_files(&paths, &config);

    // 0) 加载项资源：一次写入本机缓存，后续只从本机读取
    if let Err(err) = assets::ensure_web_cache(&paths.data_dir, &state) {
        logger::error(format!("加载项资源缓存失败: {err}"));
    }

    // 1) 证书
    let cert = match tls::ensure_cert(&paths, &state) {
        Ok(info) => Some(info),
        Err(err) => {
            logger::error(format!("HTTPS 证书不可用，将退化为 HTTP: {err}"));
            None
        }
    };

    log_startup_diagnostics(&paths, &state, &config, cert.as_ref());

    if diagnostics {
        run_diagnostics(paths, config, state, cert);
        return;
    }

    // `--serve`：仅启动本机服务与加载项注册，不创建窗口，供自动化测试/集成使用。
    if serve_only {
        let server = match http::start(
            paths.clone(),
            config.clone(),
            state.clone(),
            Box::new(|_| {}),
            cert,
        ) {
            Ok(server) => server,
            Err(err) => {
                println!("{}", json!({ "ok": false, "error": err }));
                std::process::exit(1);
            }
        };
        let install = addin::ensure_installed(&paths, &state, &server.base_url, server.port);
        println!(
            "{}",
            json!({
                "ok": true,
                "mode": "serve",
                "baseUrl": server.base_url,
                "port": server.port,
                "protocol": server.protocol,
                "tls": server.tls_ok,
                "install": install.map(|r| json!({
                    "version": r.version,
                    "changed": r.changed,
                    "manifestPath": r.manifest_path.display().to_string(),
                })).unwrap_or_else(|e| json!({ "error": e })),
            })
        );
        let seconds = if serve_seconds == 0 { 3600 } else { serve_seconds };
        std::thread::sleep(std::time::Duration::from_secs(seconds));
        return;
    }

    // 2) 本机服务 + 事件循环
    let event_loop = EventLoopBuilder::<http::AppCommand>::with_user_event().build();
    let proxy = event_loop.create_proxy();
    let server_proxy = proxy.clone();
    let server = match http::start(
        paths.clone(),
        config.clone(),
        state.clone(),
        Box::new(move |command| {
            let _ = server_proxy.send_event(command);
        }),
        cert,
    ) {
        Ok(server) => server,
        Err(err) => {
            logger::error(format!("启动本机服务失败: {err}"));
            winui::message_box(
                "SchemaAI 启动失败",
                &format!("本机服务无法启动：\n{err}"),
                winui::MsgKind::Error,
            );
            return;
        }
    };

    // 3) 自动安装 / 更新 Office 加载项
    let mut addin_tip = String::new();
    match addin::ensure_installed(&paths, &state, &server.base_url, server.port) {
        Ok(report) => {
            logger::info(format!(
                "加载项状态: version={} changed={} officeRunning={}",
                report.version, report.changed, report.office_running
            ));
            if report.office_running {
                addin_tip = "Office 正在运行，重启 Word / Excel 后加载项才会出现。".to_string();
            }
        }
        Err(err) => {
            logger::error(format!("自动安装 Office 加载项失败: {err}"));
            addin_tip = format!("自动安装加载项失败：{err}");
        }
    }
    events::publish(json!({
        "type": "addin",
        "baseUrl": server.base_url,
        "port": server.port,
        "tls": server.tls_ok,
    }));

    // 4) 开机自启状态同步
    let app_cfg = config.get();
    if app_cfg["app"]["autoStart"].as_bool().unwrap_or(false) && !winui::autostart_enabled() {
        let _ = winui::set_autostart(true);
    }

    // 5) 主窗口 + WebView2
    let window_icon = Icon::from_rgba(ICON_RGBA.to_vec(), ICON_SIZE, ICON_SIZE).ok();
    let window = match WindowBuilder::new()
        .with_title(winui::WINDOW_TITLE)
        .with_inner_size(LogicalSize::new(1040.0, 640.0))
        .with_min_inner_size(LogicalSize::new(920.0, 560.0))
        .with_window_icon(window_icon)
        .build(&event_loop)
    {
        Ok(window) => window,
        Err(err) => {
            logger::error(format!("创建窗口失败: {err}"));
            winui::message_box(
                "SchemaAI 启动失败",
                &format!("创建窗口失败：\n{err}"),
                winui::MsgKind::Error,
            );
            return;
        }
    };

    // 固定放到屏幕左上角附近，避免 Windows 默认级联位置把高 DPI 下的窗口推到屏幕外
    window.set_outer_position(tao::dpi::PhysicalPosition::new(24, 16));

    let entry_url = if preview_addin {
        format!("{}/Home.html", server.base_url)
    } else {
        format!("{}/app/index.html", server.base_url)
    };
    logger::info(format!("加载桌面端界面: {entry_url}"));
    // WebView2 用户数据放到 data\webview2，避免在程序目录生成 `<exe>.WebView2` 文件夹
    let mut web_context = WebContext::new(Some(paths.webview_data_dir()));
    let webview = match WebViewBuilder::new_with_web_context(&mut web_context)
        .with_url(entry_url)
        .with_devtools(cfg!(debug_assertions))
        .build(&window)
    {
        Ok(webview) => webview,
        Err(err) => {
            logger::error(format!("创建 WebView 失败: {err}"));
            winui::message_box(
                "SchemaAI 启动失败",
                &format!("WebView2 初始化失败：\n{err}\n\n请确认系统已安装 Microsoft Edge WebView2 运行时。"),
                winui::MsgKind::Error,
            );
            return;
        }
    };

    if !addin_tip.is_empty() {
        logger::warn(&addin_tip);
    }

    let config_for_loop = config.clone();
    event_loop.run(move |event, _, control_flow| {
        *control_flow = ControlFlow::Wait;
        match event {
            Event::UserEvent(http::AppCommand::Focus) => {
                window.set_minimized(false);
                window.set_visible(true);
                window.set_focus();
            }
            Event::UserEvent(http::AppCommand::Navigate(url)) => {
                let _ = webview.load_url(&url);
                window.set_minimized(false);
                window.set_visible(true);
                window.set_focus();
            }
            Event::UserEvent(http::AppCommand::Quit) => {
                logger::info("收到退出指令，正在关闭");
                *control_flow = ControlFlow::Exit;
            }
            Event::WindowEvent {
                event: WindowEvent::CloseRequested,
                ..
            } => {
                let confirm = config_for_loop.get()["app"]["closeConfirm"]
                    .as_bool()
                    .unwrap_or(true);
                let should_exit = if confirm { winui::confirm_exit() } else { true };
                if should_exit {
                    logger::info("窗口关闭，进程退出");
                    *control_flow = ControlFlow::Exit;
                }
            }
            _ => {}
        }
    });
}

/// `--diagnostics`：无需图形界面，输出环境、服务、加载项状态，便于自动化验证。

/// 启动时把加载项、证书、Office 等排查信息写入日志（不在界面上展示）。
fn log_startup_diagnostics(
    paths: &paths::Paths,
    state: &state::StateStore,
    config: &config::ConfigStore,
    cert: Option<&tls::CertInfo>,
) {
    let cfg = config.get();
    let key_len = cfg["key"].as_str().map(|k| k.chars().count()).unwrap_or(0);
    logger::info(format!(
        "数据目录: {}  日志目录: {}",
        paths.data_dir.display(),
        paths.log_dir().display()
    ));
    logger::info(format!(
        "AI 配置: model={} url={} keyLen={} searchUrl={}",
        cfg["model"].as_str().unwrap_or(""),
        cfg["url"].as_str().unwrap_or(""),
        key_len,
        cfg["searchUrl"].as_str().unwrap_or("")
    ));
    logger::info(format!("加载项状态: {}", addin::status(paths, state)));
    logger::info(format!("Office 环境: {}", office::status()));
    match cert {
        Some(info) => logger::info(format!(
            "证书状态: caThumbprint={} leafThumbprint={} notAfter={}",
            info.ca_thumbprint, info.leaf_thumbprint, info.not_after
        )),
        None => logger::warn("证书状态: 不可用（HTTPS 未启用）"),
    }
}

fn run_diagnostics(
    paths: paths::Paths,
    config: Arc<config::ConfigStore>,
    state: Arc<state::StateStore>,
    cert: Option<tls::CertInfo>,
) {
    let server = match http::start(
        paths.clone(),
        config.clone(),
        state.clone(),
        Box::new(|_| {}),
        cert,
    ) {
        Ok(server) => server,
        Err(err) => {
            println!("{}", json!({ "ok": false, "error": err }));
            std::process::exit(1);
        }
    };

    let install_result = addin::ensure_installed(&paths, &state, &server.base_url, server.port);
    let config_snapshot = config.get();
    let report = json!({
        "ok": true,
        "version": env!("CARGO_PKG_VERSION"),
        "server": {
            "baseUrl": server.base_url,
            "port": server.port,
            "protocol": server.protocol,
            "tls": server.tls_ok,
            "caThumbprint": server.ca_thumbprint,
            "certNotAfter": server.cert_not_after,
        },
        "addin": addin::status(&paths, &state),
        "install": install_result.as_ref().map(|r| json!({
            "version": r.version,
            "changed": r.changed,
            "manifestPath": r.manifest_path.display().to_string(),
            "officeRunning": r.office_running,
        })).unwrap_or_else(|e| json!({ "error": e })),
        "cert": tls::cert_status(&state),
        "office": office::status(),
        "paths": {
            "dataDir": paths.data_dir.display().to_string(),
            "manifest": paths.installed_manifest().display().to_string(),
            "logDir": paths.log_dir().display().to_string(),
        },
        "configSummary": {
            "teacher": config_snapshot["teacher"],
            "major": config_snapshot["major"],
            "model": config_snapshot["model"],
            "url": config_snapshot["url"],
            "hasKey": !config_snapshot["key"].as_str().unwrap_or("").is_empty(),
            "savePath": config_snapshot["savePath"],
            "classes": config_snapshot["classes"],
            "courses": config_snapshot["courses"],
            "timetableFilled": filled_cells(&config_snapshot["timetable"]),
        },
        "logDir": paths.log_dir().display().to_string(),
    });
    println!("{}", serde_json::to_string_pretty(&report).unwrap_or_default());
    std::process::exit(0);
}

fn filled_cells(timetable: &serde_json::Value) -> usize {
    let mut count = 0;
    if let Some(days) = timetable.as_array() {
        for day in days {
            if let Some(periods) = day.as_array() {
                for cell in periods {
                    if cell["course"].as_str().map(|s| !s.trim().is_empty()).unwrap_or(false) {
                        count += 1;
                    }
                }
            }
        }
    }
    count
}
