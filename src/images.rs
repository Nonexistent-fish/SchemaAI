//! 自动配图搜索：为教案生成自动搜索相关图片（Bing 图片搜索 + 本地缓存）。
//!
//! Office 加载项通过本机 API 调用，无需浏览器跨域配置；返回可直接用于 AI 请求的 base64 DataURL。

use std::collections::HashMap;
use std::io::{Read, Write};
use std::net::{TcpStream, ToSocketAddrs};
use std::sync::{Mutex, OnceLock};
use std::time::{Duration, Instant};

use base64::Engine;
use percent_encoding::{utf8_percent_encode, NON_ALPHANUMERIC};
use serde_json::{json, Value};

const USER_AGENT: &str =
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0 Safari/537.36";
const MAX_IMAGE_BYTES: usize = 1200 * 1024;
const MIN_IMAGE_BYTES: usize = 12 * 1024;
const CACHE_TTL_SECS: u64 = 900;

struct HttpResponse {
    status: u16,
    headers: Vec<(String, String)>,
    body: Vec<u8>,
    final_url: String,
}

fn header_value(headers: &[(String, String)], name: &str) -> Option<String> {
    headers
        .iter()
        .find(|(key, _)| key.eq_ignore_ascii_case(name))
        .map(|(_, value)| value.clone())
}

fn parse_url(raw_url: &str) -> Result<(bool, String, u16, String), String> {
    let url = raw_url.trim();
    let (secure, rest) = if let Some(rest) = url.strip_prefix("https://") {
        (true, rest)
    } else if let Some(rest) = url.strip_prefix("http://") {
        (false, rest)
    } else {
        return Err("仅支持 http/https 图片地址".to_string());
    };
    let (authority, path) = match rest.find('/') {
        Some(index) => (&rest[..index], &rest[index..]),
        None => (rest, "/"),
    };
    let default_port = if secure { 443 } else { 80 };
    let (host, port) = match authority.rsplit_once(':') {
        Some((host, port_text)) if port_text.chars().all(|c| c.is_ascii_digit()) => {
            (host.to_string(), port_text.parse::<u16>().map_err(|_| "端口无效".to_string())?)
        }
        _ => (authority.to_string(), default_port),
    };
    if host.is_empty() {
        return Err("图片地址缺少主机名".to_string());
    }
    Ok((secure, host, port, path.to_string()))
}

fn http_get(url: &str, max_bytes: usize, extra_headers: &[(String, String)]) -> Result<HttpResponse, String> {
    let mut current_url = url.to_string();
    for _ in 0..4 {
        let (secure, host, port, path) = parse_url(&current_url)?;
        let address = format!("{host}:{port}");
        let mut addresses = address.to_socket_addrs().map_err(|e| format!("域名解析失败: {e}"))?;
        let socket_address = addresses.next().ok_or_else(|| "域名解析无结果".to_string())?;
        let tcp = TcpStream::connect_timeout(&socket_address, Duration::from_secs(12))
            .map_err(|e| format!("连接失败: {e}"))?;
        let _ = tcp.set_read_timeout(Some(Duration::from_secs(20)));
        let _ = tcp.set_write_timeout(Some(Duration::from_secs(10)));
        let host_header = if (secure && port == 443) || (!secure && port == 80) {
            host.clone()
        } else {
            format!("{host}:{port}")
        };
        let mut extra_lines = String::new();
        for (name, value) in extra_headers {
            extra_lines.push_str(&format!("{name}: {value}\r\n"));
        }
        let request = format!(
            "GET {path} HTTP/1.1\r\nHost: {host_header}\r\nUser-Agent: {USER_AGENT}\r\nAccept: text/html,application/json,image/*,*/*\r\nAccept-Language: zh-CN,zh;q=0.9\r\n{extra_lines}Connection: close\r\n\r\n"
        );
        let mut response_bytes = Vec::new();
        if secure {
            let connector = native_tls::TlsConnector::builder()
                .build()
                .map_err(|e| format!("TLS 初始化失败: {e}"))?;
            let mut stream = connector
                .connect(&host, tcp)
                .map_err(|e| format!("TLS 握手失败: {e}"))?;
            stream
                .write_all(request.as_bytes())
                .map_err(|e| format!("发送请求失败: {e}"))?;
            let mut buffer = [0u8; 16384];
            loop {
                match stream.read(&mut buffer) {
                    Ok(0) => break,
                    Ok(read) => {
                        response_bytes.extend_from_slice(&buffer[..read]);
                        if response_bytes.len() > max_bytes {
                            break;
                        }
                    }
                    Err(e) => return Err(format!("读取响应失败: {e}")),
                }
            }
        } else {
            let mut stream = tcp;
            stream
                .write_all(request.as_bytes())
                .map_err(|e| format!("发送请求失败: {e}"))?;
            let mut buffer = [0u8; 16384];
            loop {
                match stream.read(&mut buffer) {
                    Ok(0) => break,
                    Ok(read) => {
                        response_bytes.extend_from_slice(&buffer[..read]);
                        if response_bytes.len() > max_bytes {
                            break;
                        }
                    }
                    Err(e) => return Err(format!("读取响应失败: {e}")),
                }
            }
        }

        let split = find_subsequence(&response_bytes, b"\r\n\r\n")
            .ok_or_else(|| "响应格式错误".to_string())?;
        let head_text = String::from_utf8_lossy(&response_bytes[..split]).to_string();
        let body = response_bytes[split + 4..].to_vec();
        let mut lines = head_text.split("\r\n");
        let status = lines
            .next()
            .and_then(|line| line.split_whitespace().nth(1))
            .and_then(|code| code.parse::<u16>().ok())
            .unwrap_or(0);
        let headers: Vec<(String, String)> = lines
            .filter_map(|line| line.split_once(':'))
            .map(|(name, value)| (name.trim().to_string(), value.trim().to_string()))
            .collect();

        if (300..400).contains(&status) {
            if let Some(location) = header_value(&headers, "location") {
                let next = if location.starts_with("http://") || location.starts_with("https://") {
                    location
                } else if location.starts_with('/') {
                    format!(
                        "{}://{}{}",
                        if secure { "https" } else { "http" },
                        host_header,
                        location
                    )
                } else {
                    return Err("重定向地址无效".to_string());
                };
                current_url = next;
                continue;
            }
        }
        let chunked = header_value(&headers, "transfer-encoding")
            .map(|value| value.to_ascii_lowercase().contains("chunked"))
            .unwrap_or(false);
        let body = if chunked {
            decode_chunked_bytes(&body)
        } else {
            body
        };
        return Ok(HttpResponse {
            status,
            headers,
            body,
            final_url: current_url,
        });
    }
    Err("重定向次数过多".to_string())
}

fn find_subsequence(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    haystack.windows(needle.len()).position(|window| window == needle)
}

/// 基于字节的 chunked 解码（图片/HTML 响应可能是 chunked）。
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

fn html_unescape(text: &str) -> String {
    text.replace("&quot;", "\"")
        .replace("&#x2F;", "/")
        .replace("&#47;", "/")
        .replace("&amp;", "&")
        .replace("\\/", "/")
}

fn extract_image_urls(html: &str) -> Vec<String> {
    let mut urls: Vec<String> = Vec::new();
    // 只取主结果中的原图地址（turl 会混入页面其他推荐图，导致搜到无关图片）
    for marker in ["murl&quot;:&quot;", "\"murl\":\"", "murl=\""] {
        collect_urls(html, marker, &mut urls);
    }
    urls
}

/// 只提取 Bing 图片主结果列表（<li data-idx=...> 内的 iusc 项）的图片地址，
/// 避免把页面顶部广告、相关推荐等无关图片混入搜索结果。
fn extract_main_result_urls(html: &str) -> Vec<String> {
    let mut urls: Vec<String> = Vec::new();
    let mut search_from = 0usize;
    while search_from < html.len() {
        let Some(relative) = html[search_from..].find("data-idx") else { break };
        let start = search_from + relative;
        let rest = &html[start..];
        let Some(end_relative) = rest.find("</li>") else { break };
        let chunk = &rest[..end_relative];
        if chunk.contains("iusc") {
            if let Some(raw_m) = extract_html_attr(chunk, "m=\"") {
                let decoded = html_unescape(&raw_m);
                if let Ok(value) = serde_json::from_str::<serde_json::Value>(&decoded) {
                    if let Some(original) = value.get("murl").and_then(|v| v.as_str()) {
                        let candidate = html_unescape(original);
                        if candidate.starts_with("http") && !urls.iter().any(|item| item == &candidate) {
                            urls.push(candidate);
                        }
                    }
                }
            }
        }
        search_from = start + end_relative + 5;
    }
    urls
}

fn extract_html_attr(chunk: &str, marker: &str) -> Option<String> {
    let start = chunk.find(marker)? + marker.len();
    let rest = &chunk[start..];
    let end = rest.find('"')?;
    Some(rest[..end].to_string())
}

fn collect_urls(html: &str, marker: &str, urls: &mut Vec<String>) {
    let mut rest = html;
    while let Some(index) = rest.find(marker) {
        rest = &rest[index + marker.len()..];
        let mut end = rest
            .find("&quot;")
            .or_else(|| rest.find('"'))
            .unwrap_or(rest.len().min(400));
        // 保证不会切在多字节 UTF-8 字符中间
        while end > 0 && !rest.is_char_boundary(end) {
            end -= 1;
        }
        let candidate = html_unescape(&rest[..end]);
        let lower = candidate.to_ascii_lowercase();
        let has_extension = [".jpg", ".jpeg", ".png", ".webp", ".bmp"]
            .iter()
            .any(|ext| lower.contains(ext));
        // Bing 缩略图地址通常没有扩展名（tse*.mm.bing.net/th?id=...），需要单独放行
        let bing_thumbnail = lower.contains("mm.bing.net") || lower.contains("th?id=");
        if (lower.starts_with("http://") || lower.starts_with("https://"))
            && (has_extension || bing_thumbnail)
            && !urls.iter().any(|item| item == &candidate)
        {
            urls.push(candidate);
        }
    }
}

fn cache() -> &'static Mutex<HashMap<String, (Instant, Value)>> {
    static CACHE: OnceLock<Mutex<HashMap<String, (Instant, Value)>>> = OnceLock::new();
    CACHE.get_or_init(|| Mutex::new(HashMap::new()))
}

/// 搜索图片，返回 `[{ dataUrl, sourceUrl, mime }]`。
/// 优先使用用户配置的搜索接口；未配置或失败时回退到内置 Bing 图片搜索。
pub fn search_images(query: &str, count: usize, search_url: &str, search_key: &str) -> Value {
    let trimmed = query.trim();
    if trimmed.is_empty() {
        return json!({ "ok": false, "error": "搜索关键词为空" });
    }
    let count = count.clamp(1, 4);
    let custom = !search_url.trim().is_empty();
    let cache_key = format!(
        "{trimmed}::{count}::{}",
        if custom { search_url.trim() } else { "builtin" }
    );
    if let Ok(locked) = cache().lock() {
        if let Some((time, value)) = locked.get(&cache_key) {
            if time.elapsed().as_secs() < CACHE_TTL_SECS {
                return value.clone();
            }
        }
    }

    let result = if custom {
        match do_custom_search(trimmed, count, search_url.trim(), search_key.trim()) {
            Ok(images) => json!({
                "ok": true,
                "images": images,
                "query": trimmed,
                "source": "custom"
            }),
            Err(custom_error) => match do_search_builtin(trimmed, count) {
                Ok((images, source)) => json!({
                    "ok": true,
                    "images": images,
                    "query": trimmed,
                    "source": source,
                    "note": format!("自定义搜索接口不可用，已回退内置搜索：{custom_error}")
                }),
                Err(error) => json!({
                    "ok": false,
                    "error": format!("自定义搜索失败：{custom_error}；内置搜索失败：{error}"),
                    "query": trimmed
                }),
            },
        }
    } else {
        match do_search_builtin(trimmed, count) {
            Ok((images, source)) => json!({ "ok": true, "images": images, "query": trimmed, "source": source }),
            Err(error) => json!({ "ok": false, "error": error, "query": trimmed }),
        }
    };
    if let Ok(mut locked) = cache().lock() {
        locked.insert(cache_key, (Instant::now(), result.clone()));
    }
    result
}

/// 用户自定义搜索接口（JSON 返回，支持 {query} / {key} 占位符，未写占位符时自动追加 ?q=）。
fn do_custom_search(
    query: &str,
    count: usize,
    api_url: &str,
    api_key: &str,
) -> Result<Vec<Value>, String> {
    let encoded = utf8_percent_encode(query, NON_ALPHANUMERIC).to_string();
    let mut url = api_url.to_string();
    if url.contains("{query}") {
        url = url.replace("{query}", &encoded);
    } else if url.contains('?') {
        url = format!("{url}&q={encoded}");
    } else {
        url = format!("{url}?q={encoded}");
    }
    if !api_key.is_empty() && url.contains("{key}") {
        url = url.replace("{key}", api_key);
    }

    let host = parse_url(&url).map(|(_, host, _, _)| host).unwrap_or_default();
    let mut headers: Vec<(String, String)> = vec![(
        "Accept".to_string(),
        "application/json".to_string(),
    )];
    if !api_key.is_empty() {
        if host.contains("bing.microsoft.com") {
            headers.push(("Ocp-Apim-Subscription-Key".to_string(), api_key.to_string()));
        } else {
            headers.push(("Authorization".to_string(), format!("Bearer {api_key}")));
        }
    }

    let response = http_get(&url, 4 * 1024 * 1024, &headers)?;
    if response.status < 200 || response.status >= 300 {
        return Err(format!("搜索接口返回 HTTP {}", response.status));
    }
    let json_text = String::from_utf8_lossy(&response.body).to_string();
    let value: Value = serde_json::from_str(&json_text)
        .map_err(|_| "搜索接口返回内容不是 JSON".to_string())?;
    let mut candidates: Vec<String> = Vec::new();
    collect_json_image_urls(&value, &mut candidates);
    candidates.retain(|url| url.starts_with("http://") || url.starts_with("https://"));
    if candidates.is_empty() {
        return Err("搜索接口未返回可识别的图片地址".to_string());
    }
    candidates.truncate(count * 8);
    download_images(candidates, count)
}

/// 从常见的搜索 API JSON 中提取图片地址（Bing/Google/SerpAPI 等）。
fn collect_json_image_urls(value: &Value, urls: &mut Vec<String>) {
    match value {
        Value::Array(items) => {
            for item in items {
                collect_json_image_urls(item, urls);
            }
        }
        Value::Object(map) => {
            for key in [
                "contentUrl",
                "thumbnailLink",
                "link",
                "url",
                "image",
                "original",
                "src",
                "sourceUrl",
                "thumbnail",
            ] {
                if let Some(Value::String(candidate)) = map.get(key) {
                    if !urls.iter().any(|item| item == candidate) {
                        urls.push(candidate.clone());
                    }
                }
            }
            for key in ["value", "items", "images", "data", "results", "photos"] {
                if let Some(nested) = map.get(key) {
                    collect_json_image_urls(nested, urls);
                }
            }
        }
        _ => {}
    }
}

fn download_images(candidates: Vec<String>, count: usize) -> Result<Vec<Value>, String> {
    let titled: Vec<(String, String)> = candidates.into_iter().map(|url| (url, String::new())).collect();
    download_titled_images(titled, count)
}

fn download_titled_images(candidates: Vec<(String, String)>, count: usize) -> Result<Vec<Value>, String> {
    let mut images = Vec::new();
    for (candidate, title) in candidates {
        if images.len() >= count {
            break;
        }
        let Ok(download) = http_get(&candidate, MAX_IMAGE_BYTES + 1024 * 64, &[]) else {
            continue;
        };
        if download.status < 200 || download.status >= 300 {
            continue;
        }
        if download.body.len() < MIN_IMAGE_BYTES || download.body.len() > MAX_IMAGE_BYTES {
            continue;
        }
        let content_type = header_value(&download.headers, "content-type")
            .unwrap_or_default()
            .to_ascii_lowercase();
        let mime = if content_type.contains("png") {
            "image/png"
        } else if content_type.contains("webp") {
            "image/webp"
        } else if content_type.contains("gif") {
            "image/gif"
        } else if content_type.contains("jpeg") || content_type.contains("jpg") {
            "image/jpeg"
        } else {
            continue;
        };
        let base64 = base64::engine::general_purpose::STANDARD.encode(&download.body);
        images.push(json!({
            "dataUrl": format!("data:{mime};base64,{base64}"),
            "sourceUrl": download.final_url,
            "title": title,
            "mime": mime,
        }));
    }
    if images.is_empty() {
        return Err("图片下载失败或格式不受支持".to_string());
    }
    Ok(images)
}

/// 内置搜索：优先 360 图片（中文教材类图片相关度高），失败时回退 Bing。
fn do_search_builtin(query: &str, count: usize) -> Result<(Vec<Value>, &'static str), String> {
    match do_search_360(query, count) {
        Ok(images) => Ok((images, "360")),
        Err(error_360) => match do_search_bing(query, count) {
            Ok(images) => Ok((images, "bing")),
            Err(error_bing) => Err(format!("360 搜索失败：{error_360}；Bing 搜索失败：{error_bing}")),
        },
    }
}

/// 360 图片搜索（JSON 接口），返回带标题的缩略图（缩略图站点更稳定，避免原站防盗链）。
fn do_search_360(query: &str, count: usize) -> Result<Vec<Value>, String> {
    let encoded = utf8_percent_encode(query, NON_ALPHANUMERIC).to_string();
    let page_size = (count * 6).max(12);
    let search_url = format!(
        "https://image.so.com/j?q={encoded}&src=srp&correct={encoded}&sn=0&pn={page_size}"
    );
    let headers = vec![
        ("Accept".to_string(), "application/json".to_string()),
        ("Referer".to_string(), "https://image.so.com/".to_string()),
    ];
    let response = http_get(&search_url, 3 * 1024 * 1024, &headers)?;
    if response.status < 200 || response.status >= 300 {
        return Err(format!("360 图片搜索失败（HTTP {}）", response.status));
    }
    let json_text = String::from_utf8_lossy(&response.body).to_string();
    let value: Value = serde_json::from_str(&json_text).map_err(|_| "360 搜索返回非 JSON".to_string())?;
    let Some(items) = value.get("list").and_then(Value::as_array) else {
        return Err("360 搜索未返回图片列表".to_string());
    };
    let mut candidates: Vec<(String, String)> = Vec::new();
    for item in items {
        let title = item
            .get("title")
            .and_then(Value::as_str)
            .unwrap_or("")
            .to_string();
        let candidate = item
            .get("thumb")
            .and_then(Value::as_str)
            .or_else(|| item.get("img").and_then(Value::as_str))
            .unwrap_or("");
        if !candidate.starts_with("http") {
            continue;
        }
        if !candidates.iter().any(|(url, _)| url == candidate) {
            candidates.push((candidate.to_string(), title));
        }
    }
    if candidates.is_empty() {
        return Err("360 搜索未返回可用图片地址".to_string());
    }
    candidates.truncate(count * 4);
    download_titled_images(candidates, count)
}

/// Bing 图片搜索（仅作为 360 搜索失败时的兜底）。
fn do_search_bing(query: &str, count: usize) -> Result<Vec<Value>, String> {
    let encoded = utf8_percent_encode(query, NON_ALPHANUMERIC).to_string();
    let search_url = format!(
        "https://cn.bing.com/images/search?q={encoded}&first=1&tsc=ImageBasicHover"
    );
    let page = http_get(&search_url, 3 * 1024 * 1024, &[])?;
    if page.status < 200 || page.status >= 300 {
        return Err(format!("Bing 图片搜索失败（HTTP {}）", page.status));
    }
    let html = String::from_utf8_lossy(&page.body).to_string();
    let mut candidates = extract_main_result_urls(&html);
    if candidates.is_empty() {
        candidates = extract_image_urls(&html);
    }
    if candidates.is_empty() {
        return Err("Bing 未找到合适的图片结果".to_string());
    }
    candidates.truncate(count * 6);
    download_images(candidates, count)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn extract_murls() {
        let html = r#"{"murl":"https://a.com/x.jpg"}, "murl&quot;:&quot;https://b.com/y.png&quot;"#;
        let urls = extract_image_urls(html);
        assert!(urls.iter().any(|u| u.contains("a.com/x.jpg")));
        assert!(urls.iter().any(|u| u.contains("b.com/y.png")));
    }
}
