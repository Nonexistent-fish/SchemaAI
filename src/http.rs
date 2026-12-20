//! 本机 HTTP(S) 服务：托管 Office 加载项静态资源、桌面端界面与配置 API。
//!
//! 设计要点：
//! - 仅监听回环地址（127.0.0.1 / ::1），不对外网暴露；
//! - 使用 HTTPS + 当前用户受信任的自签名证书（Office 加载项强制要求 HTTPS）；
//! - 手写极简 HTTP/1.1 实现（单请求/连接 + SSE 长连接），避免引入异步运行时。

use std::collections::HashMap;
use std::io::{BufReader, Read, Write};
use std::net::{Ipv4Addr, Ipv6Addr, SocketAddr, TcpListener, TcpStream};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;
use std::thread;
use std::time::Duration;

use native_tls::TlsAcceptor;
use serde_json::{json, Value};

use crate::addin;
use crate::api;
use crate::config::{ConfigStore, DEFAULT_PORT};
use crate::events;
use crate::logger;
use crate::office;
use crate::paths::Paths;
use crate::state::StateStore;
use crate::tls::CertInfo;

/// 由 HTTP 线程发回主线程（事件循环）的命令。
#[derive(Debug, Clone)]
pub enum AppCommand {
    /// 把主窗口带到前台
    Focus,
    /// 在窗口内导航到指定页面（用于加载项深链接到某个设置页）
    Navigate(String),
    /// 退出应用
    Quit,
}

pub struct ServerContext {
    pub paths: Paths,
    pub config: Arc<ConfigStore>,
    pub state: Arc<StateStore>,
    pub port: u16,
    pub protocol: String,
    pub base_url: String,
    pub tls_ok: bool,
    pub ca_thumbprint: String,
    pub cert_not_after: String,
    pub shutdown: Arc<AtomicBool>,
    pub proxy: Box<dyn Fn(AppCommand) + Send + Sync>,
}

pub struct ServerHandle {
    pub port: u16,
    pub protocol: String,
    pub base_url: String,
    pub tls_ok: bool,
    pub ca_thumbprint: String,
    pub cert_not_after: String,
    pub shutdown: Arc<AtomicBool>,
}

#[derive(Debug)]
pub struct Request {
    pub method: String,
    pub path: String,
    pub query: HashMap<String, String>,
    pub headers: HashMap<String, String>,
    pub body: Vec<u8>,
}

impl Request {
    pub fn json_body(&self) -> Result<Value, String> {
        if self.body.is_empty() {
            return Ok(json!({}));
        }
        serde_json::from_slice(&self.body).map_err(|e| format!("请求体不是合法 JSON: {e}"))
    }

    pub fn header(&self, name: &str) -> Option<&str> {
        self.headers.get(&name.to_ascii_lowercase()).map(|s| s.as_str())
    }
}

pub struct Response {
    pub status: u16,
    pub content_type: String,
    pub headers: Vec<(String, String)>,
    pub body: Vec<u8>,
}

impl Response {
    pub fn json(value: &Value) -> Self {
        Self {
            status: 200,
            content_type: "application/json; charset=utf-8".to_string(),
            headers: vec![],
            body: value.to_string().into_bytes(),
        }
    }

    pub fn error(status: u16, message: impl Into<String>) -> Self {
        Self {
            status,
            content_type: "application/json; charset=utf-8".to_string(),
            headers: vec![],
            body: json!({ "ok": false, "error": message.into() }).to_string().into_bytes(),
        }
    }

    pub fn text(status: u16, body: impl Into<String>) -> Self {
        Self {
            status,
            content_type: "text/plain; charset=utf-8".to_string(),
            headers: vec![],
            body: body.into().into_bytes(),
        }
    }

    pub fn redirect(location: &str) -> Self {
        Self {
            status: 302,
            content_type: "text/plain; charset=utf-8".to_string(),
            headers: vec![("Location".to_string(), location.to_string())],
            body: Vec::new(),
        }
    }

    pub fn bytes(content_type: &str, body: &[u8]) -> Self {
        Self {
            status: 200,
            content_type: content_type.to_string(),
            headers: vec![],
            body: body.to_vec(),
        }
    }

    pub fn with_header(mut self, name: &str, value: &str) -> Self {
        self.headers.push((name.to_string(), value.to_string()));
        self
    }
}

pub enum ApiOutcome {
    Response(Response),
    Events(std::sync::mpsc::Receiver<String>),
}

pub fn start(
    paths: Paths,
    config: Arc<ConfigStore>,
    state: Arc<StateStore>,
    proxy: Box<dyn Fn(AppCommand) + Send + Sync>,
    cert: Option<CertInfo>,
) -> Result<ServerHandle, String> {
    let desired_port = config
        .get()
        .get("server")
        .and_then(|s| s.get("port"))
        .and_then(Value::as_u64)
        .unwrap_or(DEFAULT_PORT as u64) as u16;
    let desired_port = if desired_port < 1024 { DEFAULT_PORT } else { desired_port };

    let (port, v4_listener, v6_listener) = bind_port(desired_port)?;
    let tls_ok = cert.is_some();
    let protocol = if tls_ok { "https" } else { "http" }.to_string();
    let base_url = format!("{protocol}://localhost:{port}");
    let acceptor = cert.as_ref().map(|c| Arc::new(c.acceptor.clone()));
    let (ca_thumbprint, cert_not_after) = cert
        .as_ref()
        .map(|c| (c.ca_thumbprint.clone(), c.not_after.clone()))
        .unwrap_or_default();

    if tls_ok {
        logger::info(format!("本机服务已启动: {base_url} (HTTPS)"));
    } else {
        logger::warn(format!(
            "未能启用 HTTPS，已退化为 {base_url}（Office 加载项可能拒绝加载）"
        ));
    }

    let shutdown = Arc::new(AtomicBool::new(false));
    let ctx = Arc::new(ServerContext {
        paths,
        config,
        state,
        port,
        protocol: protocol.clone(),
        base_url: base_url.clone(),
        tls_ok,
        ca_thumbprint: ca_thumbprint.clone(),
        cert_not_after: cert_not_after.clone(),
        shutdown: shutdown.clone(),
        proxy,
    });

    spawn_listener(v4_listener, ctx.clone(), acceptor.clone());
    if let Some(listener) = v6_listener {
        spawn_listener(listener, ctx.clone(), acceptor);
    }

    Ok(ServerHandle {
        port,
        protocol,
        base_url,
        tls_ok,
        ca_thumbprint,
        cert_not_after,
        shutdown,
    })
}

fn bind_port(desired: u16) -> Result<(u16, TcpListener, Option<TcpListener>), String> {
    let mut last_error = String::new();
    for offset in 0..30u16 {
        let port = desired.saturating_add(offset);
        if port < 1024 {
            continue;
        }
        let v4_addr = SocketAddr::from((Ipv4Addr::LOCALHOST, port));
        match TcpListener::bind(v4_addr) {
            Ok(v4) => {
                let v6_addr = SocketAddr::from((Ipv6Addr::LOCALHOST, port));
                let v6 = TcpListener::bind(v6_addr).ok();
                if port != desired {
                    logger::warn(format!("端口 {desired} 被占用，已改用 {port}"));
                }
                return Ok((port, v4, v6));
            }
            Err(err) => last_error = err.to_string(),
        }
    }
    Err(format!("无法绑定本机端口（{last_error}）"))
}

fn spawn_listener(listener: TcpListener, ctx: Arc<ServerContext>, acceptor: Option<Arc<TlsAcceptor>>) {
    thread::spawn(move || {
        for incoming in listener.incoming() {
            if ctx.shutdown.load(Ordering::SeqCst) {
                break;
            }
            match incoming {
                Ok(stream) => {
                    let ctx = ctx.clone();
                    let acceptor = acceptor.clone();
                    thread::spawn(move || match acceptor {
                        Some(acceptor) => match acceptor.accept(stream) {
                            Ok(tls_stream) => {
                                handle_connection(tls_stream, &ctx);
                            }
                            Err(err) => {
                                logger::warn(format!("TLS 握手失败: {err}"));
                            }
                        },
                        None => {
                            handle_connection(stream, &ctx);
                        }
                    });
                }
                Err(err) => {
                    logger::warn(format!("接受连接失败: {err}"));
                }
            }
        }
    });
}

fn handle_connection<S: Read + Write>(stream: S, ctx: &Arc<ServerContext>) {
    let mut reader = BufReader::new(stream);
    loop {
        let request = match read_request(&mut reader) {
            Ok(Some(req)) => req,
            Ok(None) => break,
            Err(err) => {
                logger::warn(format!("解析请求失败: {err}"));
                break;
            }
        };

        let keep_alive = request
            .header("connection")
            .map(|v| !v.eq_ignore_ascii_case("close"))
            .unwrap_or(false)
            && !request.path.starts_with("/api/events");

        let outcome = route(ctx, &request);
        match outcome {
            ApiOutcome::Response(response) => {
                if write_response(reader.get_mut(), &response, keep_alive).is_err() {
                    break;
                }
                if !keep_alive {
                    break;
                }
            }
            ApiOutcome::Events(receiver) => {
                write_sse(reader.get_mut(), receiver);
                break;
            }
        }
    }
    let _ = reader.get_mut().flush();
}

fn read_request<S: Read>(reader: &mut BufReader<S>) -> std::io::Result<Option<Request>> {
    let mut buffer: Vec<u8> = Vec::new();
    let mut chunk = [0u8; 8192];
    let header_end;
    loop {
        let read = reader.read(&mut chunk)?;
        if read == 0 {
            return Ok(None);
        }
        buffer.extend_from_slice(&chunk[..read]);
        if let Some(pos) = find_subsequence(&buffer, b"\r\n\r\n") {
            header_end = pos;
            break;
        }
        if buffer.len() > 128 * 1024 {
            return Ok(None);
        }
    }

    let header_text = String::from_utf8_lossy(&buffer[..header_end]).to_string();
    let mut lines = header_text.split("\r\n");
    let request_line = lines.next().unwrap_or_default();
    let mut parts = request_line.split_whitespace();
    let method = parts.next().unwrap_or("GET").to_ascii_uppercase();
    let target = parts.next().unwrap_or("/");
    let (raw_path, raw_query) = match target.split_once('?') {
        Some((p, q)) => (p, q),
        None => (target, ""),
    };
    let path = percent_encoding::percent_decode_str(raw_path)
        .decode_utf8_lossy()
        .to_string();
    let mut query = HashMap::new();
    for pair in raw_query.split('&') {
        if pair.is_empty() {
            continue;
        }
        let (k, v) = pair.split_once('=').unwrap_or((pair, ""));
        let key = percent_encoding::percent_decode_str(k).decode_utf8_lossy().to_string();
        let value = percent_encoding::percent_decode_str(v).decode_utf8_lossy().to_string();
        query.insert(key, value);
    }

    let mut headers = HashMap::new();
    for line in lines {
        if let Some((name, value)) = line.split_once(':') {
            headers.insert(name.trim().to_ascii_lowercase(), value.trim().to_string());
        }
    }

    let content_length = headers
        .get("content-length")
        .and_then(|v| v.parse::<usize>().ok())
        .unwrap_or(0);
    if content_length > 200 * 1024 * 1024 {
        return Ok(None);
    }
    let mut body = buffer[(header_end + 4)..].to_vec();
    while body.len() < content_length {
        let read = reader.read(&mut chunk)?;
        if read == 0 {
            break;
        }
        body.extend_from_slice(&chunk[..read]);
    }
    body.truncate(content_length);

    Ok(Some(Request {
        method,
        path,
        query,
        headers,
        body,
    }))
}

fn find_subsequence(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    haystack
        .windows(needle.len())
        .position(|window| window == needle)
}

fn write_response<S: Write>(stream: &mut S, response: &Response, keep_alive: bool) -> std::io::Result<()> {
    let reason = match response.status {
        200 => "OK",
        204 => "No Content",
        302 => "Found",
        400 => "Bad Request",
        401 => "Unauthorized",
        404 => "Not Found",
        405 => "Method Not Allowed",
        500 => "Internal Server Error",
        _ => "OK",
    };
    let mut head = format!(
        "HTTP/1.1 {} {}\r\nContent-Type: {}\r\nContent-Length: {}\r\nCache-Control: no-store\r\nAccess-Control-Allow-Origin: *\r\nAccess-Control-Allow-Headers: *\r\nAccess-Control-Allow-Methods: GET,POST,OPTIONS\r\nX-Content-Type-Options: nosniff\r\nConnection: {}\r\n",
        response.status,
        reason,
        response.content_type,
        response.body.len(),
        if keep_alive { "keep-alive" } else { "close" }
    );
    for (name, value) in &response.headers {
        head.push_str(&format!("{name}: {value}\r\n"));
    }
    head.push_str("\r\n");
    stream.write_all(head.as_bytes())?;
    if !response.body.is_empty() {
        stream.write_all(&response.body)?;
    }
    stream.flush()
}

fn write_sse<S: Write>(stream: &mut S, receiver: std::sync::mpsc::Receiver<String>) {
    let head = "HTTP/1.1 200 OK\r\nContent-Type: text/event-stream; charset=utf-8\r\nCache-Control: no-cache\r\nConnection: keep-alive\r\nAccess-Control-Allow-Origin: *\r\n\r\n";
    if stream.write_all(head.as_bytes()).is_err() {
        return;
    }
    let _ = stream.write_all(b": connected\n\n");
    let _ = stream.flush();
    loop {
        match receiver.recv_timeout(Duration::from_secs(15)) {
            Ok(payload) => {
                if stream
                    .write_all(format!("data: {payload}\n\n").as_bytes())
                    .is_err()
                {
                    break;
                }
                let _ = stream.flush();
            }
            Err(std::sync::mpsc::RecvTimeoutError::Timeout) => {
                if stream.write_all(b": keepalive\n\n").is_err() {
                    break;
                }
                let _ = stream.flush();
            }
            Err(std::sync::mpsc::RecvTimeoutError::Disconnected) => break,
        }
    }
}

fn route(ctx: &Arc<ServerContext>, request: &Request) -> ApiOutcome {
    if request.method == "OPTIONS" {
        return ApiOutcome::Response(Response {
            status: 204,
            content_type: "text/plain".to_string(),
            headers: vec![],
            body: Vec::new(),
        });
    }
    if request.path.starts_with("/api/") {
        return api::handle(ctx, request);
    }
    ApiOutcome::Response(serve_static(ctx, &request.path))
}

fn serve_static(ctx: &Arc<ServerContext>, path: &str) -> Response {
    if path == "/" {
        return Response::redirect("/app/");
    }
    if path == "/app" || path == "/app/" {
        return embedded_response(crate::assets::RendererAssets::get("index.html"), "text/html; charset=utf-8");
    }
    if let Some(rest) = path.strip_prefix("/app/") {
        if rest.contains("..") {
            return Response::error(404, "not found");
        }
        return renderer_file(rest);
    }
    // 版本化加载项路径：/addin/<版本>/<文件>，可被 WebView2 长期缓存
    if let Some(rest) = path.strip_prefix("/addin/") {
        let mut parts = rest.splitn(2, '/');
        let version = parts.next().unwrap_or("");
        let file = parts.next().unwrap_or("");
        if version.is_empty() || file.is_empty() || file.contains("..") {
            return Response::error(404, "not found");
        }
        return addin_cached_file(ctx, version, file, true);
    }
    let clean = path.trim_start_matches('/');
    if clean.is_empty() || clean.contains("..") {
        return Response::error(404, "not found");
    }
    // 兼容旧地址（/Home.html、/Images/... 等）
    let token = crate::assets::asset_token();
    addin_cached_file(ctx, &token, clean, false)
}

fn renderer_file(rel: &str) -> Response {
    match crate::assets::RendererAssets::get(rel) {
        Some(file) => {
            let mime = crate::assets::content_type(rel);
            Response::bytes(mime, &file.data)
        }
        None => Response::error(404, "not found"),
    }
}

/// 从本机缓存目录读取加载项文件；缓存缺失时回退到内嵌资源。
fn addin_cached_file(ctx: &ServerContext, version: &str, rel: &str, immutable: bool) -> Response {
    if version.is_empty() || rel.is_empty() || rel.contains("..") {
        return Response::error(404, "not found");
    }
    let cache_path = ctx
        .paths
        .data_dir
        .join("addin")
        .join("web")
        .join(version)
        .join(rel);
    let content = std::fs::read(&cache_path).ok().or_else(|| {
        if version == crate::assets::asset_token() {
            crate::assets::AddinAssets::get(rel).map(|file| file.data.to_vec())
        } else {
            None
        }
    });
    match content {
        Some(data) => {
            let mime = crate::assets::content_type(rel);
            let mut response = Response::bytes(mime, &data);
            if immutable && version == crate::assets::asset_token() {
                response = response.with_header("Cache-Control", "public, max-age=31536000, immutable");
            } else {
                response = response.with_header("Cache-Control", "no-cache");
            }
            response
        }
        None => Response::error(404, "not found"),
    }
}

fn embedded_response(file: Option<rust_embed::EmbeddedFile>, fallback_type: &str) -> Response {
    match file {
        Some(file) => Response::bytes(fallback_type, &file.data),
        None => Response::error(500, "界面资源缺失"),
    }
}

/// 供健康检查使用：本机服务概要。
pub fn server_summary(ctx: &ServerContext) -> Value {
    json!({
        "ok": true,
        "port": ctx.port,
        "protocol": ctx.protocol,
        "baseUrl": ctx.base_url,
        "tls": ctx.tls_ok,
        "caThumbprint": ctx.ca_thumbprint,
        "certNotAfter": ctx.cert_not_after,
    })
}

// 保持模块内引用的符号被使用（编译期依赖检查）
#[allow(dead_code)]
fn _touch(ctx: &ServerContext) {
    let _ = addin::status(&ctx.paths, &ctx.state);
    let _ = office::status();
    let _ = events::subscribe();
}
