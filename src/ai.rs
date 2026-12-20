//! AI 接口调用（统一走桌面端，避免 Office 加载项跨域限制）。
//!
//! - 加载项不再直接 fetch 外部模型接口，而是调用本机 `/api/ai/chat`；
//! - 「测试连通」会真实发送一段话并校验模型是否给出非空回复；
//! - URL 自动补全 OpenAI 兼容的 `/v1/chat/completions` 路径。

use std::io::{Read, Write};
use std::net::{TcpStream, ToSocketAddrs};
use std::time::{Duration, Instant};

use serde_json::{json, Value};

use crate::config::normalize_api_url;

/// 真实调用对话接口，返回模型原始 JSON 响应。
pub fn chat(
    raw_url: &str,
    model: &str,
    api_key: &str,
    messages: &Value,
    temperature: f64,
    max_tokens: u64,
) -> Result<Value, String> {
    chat_timed(raw_url, model, api_key, messages, temperature, max_tokens, 90)
        .map(|(value, _)| value)
}

/// 与 [`chat`] 相同，但额外返回真实网络耗时（毫秒）。
pub fn chat_with_latency(
    raw_url: &str,
    model: &str,
    api_key: &str,
    messages: &Value,
    temperature: f64,
    max_tokens: u64,
) -> Result<(Value, u128), String> {
    chat_with_latency_timeout(raw_url, model, api_key, messages, temperature, max_tokens, 90)
}

/// 指定超时时间（秒），并对网络类错误自动重试一次。
pub fn chat_with_latency_timeout(
    raw_url: &str,
    model: &str,
    api_key: &str,
    messages: &Value,
    temperature: f64,
    max_tokens: u64,
    timeout_secs: u64,
) -> Result<(Value, u128), String> {
    let timeout_secs = timeout_secs.clamp(5, 180);
    let mut last_error = String::new();
    for attempt in 0..2 {
        match chat_timed(
            raw_url,
            model,
            api_key,
            messages,
            temperature,
            max_tokens,
            timeout_secs,
        ) {
            Ok(result) => return Ok(result),
            Err(error) => {
                let retryable = is_retryable_network_error(&error);
                last_error = error;
                if !retryable || attempt == 1 {
                    break;
                }
                std::thread::sleep(Duration::from_secs(2));
            }
        }
    }
    Err(last_error)
}

fn is_retryable_network_error(message: &str) -> bool {
    [
        "连接失败",
        "读取响应失败",
        "发送请求失败",
        "TLS 握手失败",
        "域名解析失败",
        "连接超时",
    ]
    .iter()
    .any(|needle| message.contains(needle))
}

fn chat_timed(
    raw_url: &str,
    model: &str,
    api_key: &str,
    messages: &Value,
    temperature: f64,
    max_tokens: u64,
    timeout_secs: u64,
) -> Result<(Value, u128), String> {
    let endpoint_url = normalize_api_url(raw_url);
    if endpoint_url.is_empty() {
        return Err("接口地址为空".to_string());
    }
    if model.trim().is_empty() {
        return Err("模型标识为空".to_string());
    }
    let body = json!({
        "model": model,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": max_tokens,
        "stream": false
    })
    .to_string();

    let started = Instant::now();
    let response = post_json(&endpoint_url, api_key, &body, timeout_secs)?;
    let latency = started.elapsed().as_millis();
    Ok((response, latency))
}

struct Endpoint {
    secure: bool,
    host: String,
    port: u16,
    path: String,
}

fn parse_endpoint(raw_url: &str) -> Result<Endpoint, String> {
    let url = raw_url.trim();
    if url.is_empty() {
        return Err("接口地址为空".to_string());
    }
    let (secure, rest) = if let Some(rest) = url.strip_prefix("https://") {
        (true, rest)
    } else if let Some(rest) = url.strip_prefix("http://") {
        (false, rest)
    } else {
        (true, url)
    };
    let (authority, path) = match rest.find('/') {
        Some(index) => (&rest[..index], &rest[index..]),
        None => (rest, "/"),
    };
    if authority.is_empty() {
        return Err("接口地址缺少主机名".to_string());
    }
    let default_port = if secure { 443 } else { 80 };
    let (host, port) = match authority.rsplit_once(':') {
        Some((host, port_text)) if !port_text.is_empty() && port_text.chars().all(|c| c.is_ascii_digit()) => {
            (host.to_string(), port_text.parse::<u16>().map_err(|_| "端口无效".to_string())?)
        }
        _ => (authority.to_string(), default_port),
    };
    if host.is_empty() {
        return Err("接口地址缺少主机名".to_string());
    }
    Ok(Endpoint {
        secure,
        host,
        port,
        path: if path.is_empty() { "/".to_string() } else { path.to_string() },
    })
}

fn is_local_host(host: &str) -> bool {
    let lower = host.to_ascii_lowercase();
    lower == "localhost"
        || lower == "127.0.0.1"
        || lower == "::1"
        || lower == "[::1]"
        || lower.ends_with(".localhost")
}

/// 发送 JSON POST 请求（跟随最多 3 次重定向），返回解析后的 JSON。
fn post_json(url: &str, api_key: &str, body: &str, timeout_secs: u64) -> Result<Value, String> {
    let mut current_url = url.to_string();
    for _ in 0..4 {
        let endpoint = parse_endpoint(&current_url)?;
        let address = format!("{}:{}", endpoint.host, endpoint.port);
        let mut addresses = address
            .to_socket_addrs()
            .map_err(|e| format!("域名解析失败: {e}"))?;
        let socket_address = addresses.next().ok_or_else(|| "域名解析无结果".to_string())?;
        let timeout = Duration::from_secs(timeout_secs);
        let tcp = TcpStream::connect_timeout(&socket_address, Duration::from_secs(15))
            .map_err(|e| format!("连接失败: {e}"))?;
        let _ = tcp.set_read_timeout(Some(timeout));
        let _ = tcp.set_write_timeout(Some(Duration::from_secs(20)));

        let host_header = if (endpoint.secure && endpoint.port == 443)
            || (!endpoint.secure && endpoint.port == 80)
        {
            endpoint.host.clone()
        } else {
            format!("{}:{}", endpoint.host, endpoint.port)
        };
        let auth_header = if api_key.trim().is_empty() {
            String::new()
        } else {
            format!("Authorization: Bearer {}\r\n", api_key.trim())
        };
        let request = format!(
            "POST {path} HTTP/1.1\r\nHost: {host}\r\nContent-Type: application/json\r\nAccept: application/json\r\nUser-Agent: SchemaAI-Desktop\r\nConnection: close\r\n{auth}Content-Length: {length}\r\n\r\n{body}",
            path = endpoint.path,
            host = host_header,
            auth = auth_header,
            length = body.len(),
            body = body
        );

        let mut response_bytes = Vec::new();
        if endpoint.secure {
            let connector = native_tls::TlsConnector::builder()
                .build()
                .map_err(|e| format!("TLS 初始化失败: {e}"))?;
            let mut stream = connector
                .connect(&endpoint.host, tcp)
                .map_err(|e| format!("TLS 握手失败: {e}"))?;
            stream
                .write_all(request.as_bytes())
                .map_err(|e| format!("发送请求失败: {e}"))?;
            read_response(&mut stream, &mut response_bytes, timeout_secs)?;
        } else {
            let mut stream = tcp;
            stream
                .write_all(request.as_bytes())
                .map_err(|e| format!("发送请求失败: {e}"))?;
            read_response(&mut stream, &mut response_bytes, timeout_secs)?;
        }

        let split = find_subsequence(&response_bytes, b"\r\n\r\n")
            .ok_or_else(|| "服务端返回了非 HTTP 响应".to_string())?;
        let head_text = String::from_utf8_lossy(&response_bytes[..split]).to_string();
        let body_bytes = response_bytes[split + 4..].to_vec();
        let mut lines = head_text.split("\r\n");
        let status = lines
            .next()
            .and_then(|line| line.split_whitespace().nth(1))
            .and_then(|code| code.parse::<u16>().ok())
            .unwrap_or(0);
        let headers: Vec<(String, String)> = lines
            .filter_map(|line| line.split_once(':'))
            .map(|(name, value)| (name.trim().to_ascii_lowercase(), value.trim().to_string()))
            .collect();

        if (300..400).contains(&status) {
            if let Some(location) = headers
                .iter()
                .find(|(name, _)| name == "location")
                .map(|(_, value)| value.clone())
            {
                let next = if location.starts_with("http://") || location.starts_with("https://") {
                    location
                } else if location.starts_with('/') {
                    format!(
                        "{}://{}{}",
                        if endpoint.secure { "https" } else { "http" },
                        host_header,
                        location
                    )
                } else {
                    return Err("接口重定向地址无效".to_string());
                };
                current_url = next;
                continue;
            }
        }

        let chunked = headers
            .iter()
            .any(|(name, value)| name == "transfer-encoding" && value.to_ascii_lowercase().contains("chunked"));
        let decoded_bytes = if chunked {
            decode_chunked_bytes(&body_bytes)
        } else {
            body_bytes
        };
        let body_text = String::from_utf8_lossy(&decoded_bytes).to_string();

        if !(200..300).contains(&status) {
            let snippet = extract_error_message(&body_text)
                .unwrap_or_else(|| truncate(&body_text.replace('\n', " "), 160));
            return Err(format!("HTTP {status}: {snippet}"));
        }

        let parsed = serde_json::from_str::<Value>(&body_text).map_err(|_| {
            format!(
                "接口返回内容不是标准 JSON（请检查接口地址是否带有 /v1/chat/completions）：{}",
                truncate(&body_text.replace('\n', " "), 120)
            )
        })?;
        if let Some(error) = extract_error_message_from_json(&parsed) {
            return Err(error);
        }
        return Ok(parsed);
    }
    Err("重定向次数过多".to_string())
}

fn read_response(
    stream: &mut impl Read,
    buffer: &mut Vec<u8>,
    _timeout_secs: u64,
) -> Result<(), String> {
    let mut chunk = [0u8; 16384];
    loop {
        match stream.read(&mut chunk) {
            Ok(0) => break,
            Ok(read) => buffer.extend_from_slice(&chunk[..read]),
            Err(e) => return Err(format!("读取响应失败: {e}")),
        }
    }
    Ok(())
}

/// 基于字节的 chunked 解码（避免用 UTF-8 字符串按字节切片导致中文截断 panic）。
fn decode_chunked_bytes(bytes: &[u8]) -> Vec<u8> {
    let mut result = Vec::new();
    let mut rest = bytes;
    loop {
        let Some(line_end) = find_subsequence(rest, b"\r\n") else { break };
        let size_text = String::from_utf8_lossy(&rest[..line_end]).trim().to_string();
        let size = usize::from_str_radix(&size_text, 16).unwrap_or(0);
        rest = &rest[line_end + 2..];
        if size == 0 {
            break;
        }
        if rest.len() < size {
            result.extend_from_slice(rest);
            break;
        }
        result.extend_from_slice(&rest[..size]);
        rest = rest
            .get(size..)
            .and_then(|tail| tail.strip_prefix(b"\r\n"))
            .unwrap_or(&[]);
    }
    result
}

fn find_subsequence(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    haystack.windows(needle.len()).position(|window| window == needle)
}

fn extract_error_message(body: &str) -> Option<String> {
    let value = serde_json::from_str::<Value>(body).ok()?;
    extract_error_message_from_json(&value)
}

fn extract_error_message_from_json(value: &Value) -> Option<String> {
    if let Some(message) = value
        .get("error")
        .and_then(|error| error.get("message"))
        .and_then(Value::as_str)
    {
        return Some(message.to_string());
    }
    if let Some(message) = value.get("message").and_then(Value::as_str) {
        if value.get("error").is_some() || value.get("code").is_some() {
            return Some(message.to_string());
        }
    }
    if let Some(message) = value.get("error").and_then(Value::as_str) {
        return Some(message.to_string());
    }
    None
}

fn truncate(text: &str, max_chars: usize) -> String {
    let mut out = String::new();
    for (index, ch) in text.chars().enumerate() {
        if index >= max_chars {
            out.push('…');
            break;
        }
        out.push(ch);
    }
    out
}

/// 从模型响应中取出回复文本（兼容字符串 / 多模态数组 / choices[0].text）。
pub fn extract_reply(value: &Value) -> String {
    let Some(choice) = value.get("choices").and_then(Value::as_array).and_then(|items| items.first()) else {
        return String::new();
    };
    if let Some(content) = choice
        .get("message")
        .and_then(|message| message.get("content"))
    {
        if let Some(text) = content.as_str() {
            return text.trim().to_string();
        }
        if let Some(parts) = content.as_array() {
            let mut out = String::new();
            for part in parts {
                if let Some(text) = part.get("text").and_then(Value::as_str) {
                    out.push_str(text);
                }
            }
            if !out.trim().is_empty() {
                return out.trim().to_string();
            }
        }
    }
    choice
        .get("text")
        .and_then(Value::as_str)
        .map(|text| text.trim().to_string())
        .unwrap_or_default()
}

/// 「测试连通」：真实发送一句话并校验模型返回了内容。
pub fn test_connection(raw_url: &str, model: &str, api_key: &str) -> Value {
    let endpoint_url = normalize_api_url(raw_url);
    if endpoint_url.is_empty() {
        return json!({ "ok": false, "error": "接口地址为空" });
    }
    if model.trim().is_empty() {
        return json!({ "ok": false, "error": "模型标识为空" });
    }
    if api_key.trim().is_empty() {
        let host = parse_endpoint(&endpoint_url)
            .map(|endpoint| endpoint.host)
            .unwrap_or_default();
        if !is_local_host(&host) {
            return json!({
                "ok": false,
                "error": "未填写鉴权密钥，无法完成真实调用（本机地址除外）"
            });
        }
    }

    let messages = json!([
        { "role": "user", "content": "请只回复四个字：连接成功" }
    ]);
    match chat_timed(&endpoint_url, model, api_key, &messages, 0.0, 32, 40) {
        Ok((value, latency)) => {
            let reply = extract_reply(&value);
            if reply.is_empty() {
                json!({
                    "ok": false,
                    "latencyMs": latency,
                    "error": "接口返回成功但模型没有回复内容，请检查模型标识或接口地址"
                })
            } else {
                json!({
                    "ok": true,
                    "latencyMs": latency,
                    "reply": truncate(&reply, 40),
                    "detail": truncate(&reply, 80)
                })
            }
        }
        Err(error) => json!({ "ok": false, "error": error }),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn extract_reply_from_string_and_parts() {
        let value = json!({"choices": [{"message": {"content": " 连接成功 "}}]});
        assert_eq!(extract_reply(&value), "连接成功");
        let parts = json!({"choices": [{"message": {"content": [{"type":"text","text":"连接"},{"type":"text","text":"成功"}]}}]});
        assert_eq!(extract_reply(&parts), "连接成功");
    }

    #[test]
    fn local_host_detection() {
        assert!(is_local_host("localhost"));
        assert!(is_local_host("127.0.0.1"));
        assert!(!is_local_host("ai.example.com"));
    }

    #[test]
    fn decode_chunked_handles_multibyte_boundaries() {
        // 中文回复常以 4096 字节左右的 chunk 传输，chunk 边界可能刚好落在多字节字符中间
        let text = "教案讲授新课内容".repeat(1200);
        let bytes = text.as_bytes();
        let mut body = Vec::new();
        for chunk in bytes.chunks(4096) {
            body.extend_from_slice(format!("{:X}\r\n", chunk.len()).as_bytes());
            body.extend_from_slice(chunk);
            body.extend_from_slice(b"\r\n");
        }
        body.extend_from_slice(b"0\r\n\r\n");
        let decoded = decode_chunked_bytes(&body);
        assert_eq!(String::from_utf8_lossy(&decoded), text);
    }
}
