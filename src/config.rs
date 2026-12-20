//! SchemaAI 配置中心（桌面端为唯一权威来源）。
//!
//! 配置持久化在 `%APPDATA%\SchemaAI\config.json`，结构继承旧版加载项的
//! `localStorage['schema_config']`（扁平 CONFIG 键），并新增 `server` / `app`
//! 两组桌面端专属配置。桌面端 UI 与 Office 加载项通过本机 HTTP API 读写同一份配置。

use std::fs;
use std::path::PathBuf;
use std::sync::{Arc, Mutex};

use serde_json::{json, Map, Value};

pub const TIMETABLE_DAYS: usize = 5;
pub const TIMETABLE_PERIODS: usize = 6;
pub const DEFAULT_PORT: u16 = 3000;

#[derive(Debug)]
struct Inner {
    value: Value,
    rev: u64,
}

pub struct ConfigStore {
    file: PathBuf,
    inner: Mutex<Inner>,
}

impl ConfigStore {
    pub fn load(file: PathBuf) -> Arc<Self> {
        let mut rev = 1u64;
        let value = match fs::read_to_string(&file) {
            Ok(text) => match serde_json::from_str::<Value>(&text) {
                Ok(mut parsed) => {
                    if let Some(r) = parsed.get("rev").and_then(Value::as_u64) {
                        rev = r.max(1);
                    }
                    if let Some(obj) = parsed.as_object_mut() {
                        obj.remove("rev");
                    }
                    normalize(parsed)
                }
                Err(err) => {
                    crate::logger::warn(format!("配置文件解析失败，已使用默认配置: {err}"));
                    default_config()
                }
            },
            Err(_) => {
                let cfg = default_config();
                if let Some(parent) = file.parent() {
                    let _ = fs::create_dir_all(parent);
                }
                if let Ok(text) = serde_json::to_string_pretty(&with_rev(&cfg, rev)) {
                    let _ = fs::write(&file, text);
                }
                cfg
            }
        };
        Arc::new(Self {
            file,
            inner: Mutex::new(Inner { value, rev }),
        })
    }

    pub fn get(&self) -> Value {
        self.inner
            .lock()
            .map(|g| g.value.clone())
            .unwrap_or_else(|_| default_config())
    }

    pub fn rev(&self) -> u64 {
        self.inner.lock().map(|g| g.rev).unwrap_or(1)
    }

    /// 局部合并配置（桌面端与加载项都使用该入口，避免互相覆盖无关字段）。
    pub fn patch(&self, patch: &Value) -> Result<Value, String> {
        if !patch.is_object() {
            return Err("配置补丁必须是 JSON 对象".to_string());
        }
        let (value, rev) = {
            let mut guard = self.inner.lock().map_err(|_| "配置锁异常".to_string())?;
            let mut merged = guard.value.clone();
            deep_merge(&mut merged, patch);
            guard.value = normalize(merged);
            guard.rev += 1;
            (guard.value.clone(), guard.rev)
        };
        self.save(&value, rev)?;
        crate::events::publish_config(rev);
        Ok(value)
    }

    /// 整体替换（保留 rev）。
    pub fn replace(&self, next: Value) -> Result<Value, String> {
        if !next.is_object() {
            return Err("配置必须是 JSON 对象".to_string());
        }
        let (value, rev) = {
            let mut guard = self.inner.lock().map_err(|_| "配置锁异常".to_string())?;
            guard.value = normalize(next);
            guard.rev += 1;
            (guard.value.clone(), guard.rev)
        };
        self.save(&value, rev)?;
        crate::events::publish_config(rev);
        Ok(value)
    }

    /// 读取某个顶层键。
    pub fn get_key(&self, key: &str) -> Value {
        let value = self.get();
        value.get(key).cloned().unwrap_or(Value::Null)
    }

    fn save(&self, value: &Value, rev: u64) -> Result<(), String> {
        let payload = with_rev(value, rev);
        let text = serde_json::to_string_pretty(&payload).map_err(|e| e.to_string())?;
        let tmp = self.file.with_extension("json.tmp");
        fs::write(&tmp, text).map_err(|e| format!("写入配置失败: {e}"))?;
        fs::rename(&tmp, &self.file).map_err(|e| format!("保存配置失败: {e}"))?;
        Ok(())
    }

}

fn with_rev(value: &Value, rev: u64) -> Value {
    let mut obj = value.as_object().cloned().unwrap_or_default();
    obj.insert("rev".to_string(), json!(rev));
    Value::Object(obj)
}

pub fn default_config() -> Value {
    let mut timetable = Vec::new();
    for _ in 0..TIMETABLE_DAYS {
        let mut day = Vec::new();
        for _ in 0..TIMETABLE_PERIODS {
            day.push(json!({ "course": "", "classStr": "" }));
        }
        timetable.push(Value::Array(day));
    }
    json!({
        "version": 2,
        "teacher": "",
        "major": "",
        "model": "",
        "url": "",
        "key": "",
        "classes": [],
        "courses": [],
        "defaultView": "view-home",
        "namingVals": ["课题", "", "日期", ""],
        "namingSeps": ["-", "-", "-"],
        "excelNamingVals": ["教师授课日志", "", "日期", ""],
        "excelNamingSeps": ["-", "-", "-"],
        "timetable": timetable,
        "expectedStudents": {},
        "savePath": "",
        "customSyllabusRows": [],
        "customSyllabuses": [],
        "excelPlanMap": {},
        "excelDailySettingsMap": {},
        "masterContentMap": {},
        "customTemplateData": Value::Null,
        "customTemplateTitle": "",
        "customTemplateDesc": "",
        "profession": {
            "activeId": "teacher",
            "items": [{ "id": "teacher", "name": "教师", "type": "teacher" }]
        },
        "templates": [],
        "server": { "port": DEFAULT_PORT, "protocol": "https" },
        "app": {
            "autoStart": false,
            "closeConfirm": true,
            "launchOfficeOnStart": false,
            "firstRun": true,
            "autoConvertLegacy": true,
            "recentTemplates": [],
            "defaultTemplateOverrides": {},
            "activeTemplates": { "word": null, "excel": null },
            "openView": null
        }
    })
}

pub fn normalize_api_url(raw: &str) -> String {
    let mut trimmed = raw.trim().to_string();
    // 从网页/文件复制时经常带一层引号，先去掉
    loop {
        let before = trimmed.clone();
        trimmed = trimmed
            .trim_matches(|c: char| c == '"' || c == '\'' || c == '“' || c == '”' || c == '‘' || c == '’')
            .trim()
            .to_string();
        if trimmed == before {
            break;
        }
    }
    if trimmed.is_empty() {
        return String::new();
    }
    if !trimmed.starts_with("http://") && !trimmed.starts_with("https://") {
        trimmed = format!("https://{trimmed}");
    }
    // 只填了域名 / 域名+/v1 时，自动补全 OpenAI 兼容的 chat completions 路径
    let (scheme, rest) = trimmed.split_once("://").unwrap_or(("https", trimmed.as_str()));
    let (authority, path) = match rest.find('/') {
        Some(index) => (&rest[..index], &rest[index..]),
        None => (rest, ""),
    };
    if authority.is_empty() {
        return trimmed;
    }
    let lower_path = path.trim_end_matches('/').to_ascii_lowercase();
    let final_path = if lower_path.is_empty() {
        "/v1/chat/completions"
    } else if lower_path == "/v1" {
        "/v1/chat/completions"
    } else if path.ends_with("/v1/") {
        "/v1/chat/completions"
    } else {
        path
    };
    format!("{scheme}://{authority}{final_path}")
}

/// 搜索接口地址：去掉引号/空白，缺少协议时补 https（保留用户填写的路径与参数）。
pub fn normalize_search_url(raw: &str) -> String {
    let mut trimmed = raw.trim().to_string();
    loop {
        let before = trimmed.clone();
        trimmed = trimmed
            .trim_matches(|c: char| c == '"' || c == '\'' || c == '“' || c == '”' || c == '‘' || c == '’')
            .trim()
            .to_string();
        if trimmed == before {
            break;
        }
    }
    if trimmed.is_empty() {
        return String::new();
    }
    if !trimmed.starts_with("http://") && !trimmed.starts_with("https://") {
        trimmed = format!("https://{trimmed}");
    }
    trimmed
}

/// 规范化职业列表：教师为内置职业（始终存在且排第一），自定义职业保留输入框/模块/时间表配置。
fn normalize_profession(value: Option<&Value>) -> Value {
    use std::collections::HashSet;
    let mut raw_items: Vec<Value> = Vec::new();
    let mut active_id = "teacher".to_string();
    if let Some(Value::Object(prof)) = value {
        if let Some(id) = prof.get("activeId").and_then(Value::as_str) {
            if !id.trim().is_empty() {
                active_id = id.trim().to_string();
            }
        }
        if let Some(Value::Array(items)) = prof.get("items") {
            raw_items = items.clone();
        }
    }

    fn norm_field(item: &Value, fallback_id: &str) -> Value {
        let obj = item.as_object();
        let id = obj
            .and_then(|o| o.get("id"))
            .and_then(Value::as_str)
            .map(|s| s.trim().to_string())
            .filter(|s| !s.is_empty())
            .unwrap_or_else(|| fallback_id.to_string());
        let label = obj
            .and_then(|o| o.get("label"))
            .and_then(Value::as_str)
            .unwrap_or("")
            .trim()
            .to_string();
        let value = obj
            .and_then(|o| o.get("value"))
            .map(|v| as_string(Some(v)))
            .unwrap_or_default();
        json!({ "id": id, "label": label, "value": value })
    }

    let mut items: Vec<Value> = Vec::new();
    let mut seen_ids: HashSet<String> = HashSet::new();
    let mut teacher_item: Option<Value> = None;

    for (index, item) in raw_items.iter().enumerate() {
        let Some(obj) = item.as_object() else { continue };
        let mut id = obj
            .get("id")
            .and_then(Value::as_str)
            .map(|s| s.trim().to_string())
            .unwrap_or_default();
        let raw_type = obj.get("type").and_then(Value::as_str).unwrap_or("");
        let is_teacher = raw_type == "teacher" || id == "teacher";
        if is_teacher {
            id = "teacher".to_string();
        } else if id.is_empty() {
            id = format!("prof_{}", index + 1);
        }
        if !seen_ids.insert(id.clone()) {
            continue;
        }
        let name = obj
            .get("name")
            .and_then(Value::as_str)
            .map(|s| s.trim().to_string())
            .filter(|s| !s.is_empty())
            .unwrap_or_else(|| if is_teacher { "教师".to_string() } else { format!("自定义职业{}", index + 1) });
        if is_teacher {
            teacher_item = Some(json!({ "id": "teacher", "name": "教师", "type": "teacher" }));
            continue;
        }
        let fields: Vec<Value> = obj
            .get("fields")
            .and_then(Value::as_array)
            .map(|arr| {
                arr.iter()
                    .enumerate()
                    .map(|(i, f)| norm_field(f, &format!("field_{}", i + 1)))
                    .collect()
            })
            .unwrap_or_default();
        let modules: Vec<Value> = obj
            .get("modules")
            .and_then(Value::as_array)
            .map(|arr| {
                arr.iter()
                    .enumerate()
                    .filter_map(|(mi, module)| {
                        let m = module.as_object()?;
                        let mid = m
                            .get("id")
                            .and_then(Value::as_str)
                            .map(|s| s.trim().to_string())
                            .filter(|s| !s.is_empty())
                            .unwrap_or_else(|| format!("module_{}", mi + 1));
                        let mname = m
                            .get("name")
                            .and_then(Value::as_str)
                            .unwrap_or("")
                            .trim()
                            .to_string();
                        let mfields: Vec<Value> = m
                            .get("fields")
                            .and_then(Value::as_array)
                            .map(|arr| {
                                arr.iter()
                                    .enumerate()
                                    .map(|(fi, f)| norm_field(f, &format!("mfield_{}_{}", mi + 1, fi + 1)))
                                    .collect()
                            })
                            .unwrap_or_default();
                        Some(json!({ "id": mid, "name": mname, "fields": mfields }))
                    })
                    .collect()
            })
            .unwrap_or_default();
        let enable_timetable = obj.get("enableTimetable").and_then(Value::as_bool).unwrap_or(false);
        let timetable_name = obj
            .get("timetableName")
            .and_then(Value::as_str)
            .map(|s| s.trim().to_string())
            .filter(|s| !s.is_empty())
            .unwrap_or_else(|| "时间表".to_string());
        let person_name = obj
            .get("personName")
            .and_then(Value::as_str)
            .map(|s| s.trim().to_string())
            .unwrap_or_default();
        items.push(json!({
            "id": id,
            "name": name,
            "type": "custom",
            "personName": person_name,
            "fields": fields,
            "modules": modules,
            "enableTimetable": enable_timetable,
            "timetableName": timetable_name
        }));
    }

    // 教师始终排第一
    let mut ordered = vec![teacher_item.unwrap_or_else(|| json!({ "id": "teacher", "name": "教师", "type": "teacher" }))];
    ordered.extend(items);
    if !ordered.iter().any(|item| item.get("id").and_then(Value::as_str) == Some(active_id.as_str())) {
        active_id = "teacher".to_string();
    }
    json!({ "activeId": active_id, "items": ordered })
}

/// 规范化自定义模板列表（仅存自定义模板；初始模板由前端固定展示）。
fn normalize_templates(value: Option<&Value>) -> Value {
    let mut out: Vec<Value> = Vec::new();
    if let Some(Value::Array(items)) = value {
        for item in items {
            let Some(obj) = item.as_object() else { continue };
            let id = obj.get("id").and_then(Value::as_str).unwrap_or("").trim().to_string();
            let file = obj.get("file").and_then(Value::as_str).unwrap_or("").trim().to_string();
            if id.is_empty() || file.is_empty() {
                continue;
            }
            let app = match obj.get("app").and_then(Value::as_str) {
                Some("excel") => "excel",
                _ => "word",
            };
            let name = obj
                .get("name")
                .and_then(Value::as_str)
                .map(|s| s.trim().to_string())
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| "自定义模板".to_string());
            let config = match obj.get("config") {
                Some(v) if v.is_object() => v.clone(),
                _ => Value::Null,
            };
            let save_path = obj
                .get("savePath")
                .and_then(Value::as_str)
                .unwrap_or("")
                .trim()
                .to_string();
            out.push(json!({
                "id": id,
                "name": name,
                "app": app,
                "kind": "custom",
                "file": file,
                "savePath": save_path,
                "config": config,
                "createdAt": obj.get("createdAt").and_then(Value::as_str).unwrap_or("").to_string()
            }));
        }
    }
    Value::Array(out)
}

fn as_string(value: Option<&Value>) -> String {
    match value {
        Some(Value::String(s)) => s.clone(),
        Some(Value::Number(n)) => n.to_string(),
        Some(Value::Bool(b)) => b.to_string(),
        _ => String::new(),
    }
}

fn as_trimmed(value: Option<&Value>) -> String {
    as_string(value).trim().to_string()
}

fn unique_strings(value: Option<&Value>) -> Value {
    let mut out: Vec<String> = Vec::new();
    if let Some(Value::Array(items)) = value {
        for item in items {
            let text = as_string(Some(item)).trim().to_string();
            if !text.is_empty() && !out.iter().any(|v| v == &text) {
                out.push(text);
            }
        }
    }
    Value::Array(out.into_iter().map(Value::String).collect())
}

fn normalize_name_parts(value: Option<&Value>, fallback: [&str; 4]) -> Value {
    let mut out: Vec<String> = Vec::with_capacity(4);
    for i in 0..4 {
        let part = value
            .and_then(|v| v.get(i))
            .map(|v| as_string(Some(v)))
            .unwrap_or_default();
        out.push(part);
    }
    if out.iter().all(|p| p.trim().is_empty()) {
        return Value::Array(fallback.iter().map(|s| json!(s)).collect());
    }
    Value::Array(out.into_iter().map(Value::String).collect())
}

fn normalize_seps(value: Option<&Value>, fallback: [&str; 3]) -> Value {
    let mut out: Vec<String> = Vec::with_capacity(3);
    for i in 0..3 {
        let part = value
            .and_then(|v| v.get(i))
            .map(|v| as_string(Some(v)))
            .unwrap_or_default();
        let sep = if ["-", "+", " ", ","].contains(&part.as_str()) {
            part
        } else {
            fallback[i].to_string()
        };
        out.push(sep);
    }
    Value::Array(out.into_iter().map(Value::String).collect())
}

fn normalize_timetable(value: Option<&Value>) -> Value {
    let mut timetable: Vec<Value> = Vec::with_capacity(TIMETABLE_DAYS);
    for d in 0..TIMETABLE_DAYS {
        let mut day: Vec<Value> = Vec::with_capacity(TIMETABLE_PERIODS);
        for p in 0..TIMETABLE_PERIODS {
            let cell = value
                .and_then(|v| v.get(d))
                .and_then(|v| v.get(p))
                .filter(|v| v.is_object());
            day.push(json!({
                "course": cell.map(|c| as_trimmed(c.get("course"))).unwrap_or_default(),
                "classStr": cell.map(|c| as_trimmed(c.get("classStr"))).unwrap_or_default()
            }));
        }
        timetable.push(Value::Array(day));
    }
    Value::Array(timetable)
}

fn normalize_string_map(value: Option<&Value>, trim_keys: bool) -> Value {
    let mut map = Map::new();
    if let Some(Value::Object(entries)) = value {
        for (key, entry) in entries {
            let k = if trim_keys { key.trim().to_string() } else { key.clone() };
            if k.is_empty() {
                continue;
            }
            map.insert(k, json!(as_string(Some(entry))));
        }
    }
    Value::Object(map)
}

fn normalize_object_map(value: Option<&Value>) -> Value {
    match value {
        Some(Value::Object(entries)) => Value::Object(entries.clone()),
        _ => Value::Object(Map::new()),
    }
}

fn normalize_array(value: Option<&Value>) -> Value {
    match value {
        Some(Value::Array(items)) => Value::Array(items.clone()),
        _ => Value::Array(Vec::new()),
    }
}

/// 将任意来源的配置对象规整为完整、可直接使用的配置。
pub fn normalize(mut raw: Value) -> Value {
    let fallback = default_config();
    let mut obj = match raw.as_object_mut() {
        Some(obj) => obj.clone(),
        None => fallback.as_object().cloned().unwrap_or_default(),
    };
    // 先做一份快照，避免在插入新键时与 `obj` 的可变借用冲突
    let snapshot = Value::Object(obj.clone());
    let get = |key: &str| snapshot.get(key).cloned();
    obj.insert("version".into(), json!(2));
    obj.insert("teacher".into(), json!(as_trimmed(get("teacher").as_ref())));
    obj.insert("major".into(), json!(as_trimmed(get("major").as_ref())));
    obj.insert("model".into(), json!(as_trimmed(get("model").as_ref())));
    obj.insert("savePath".into(), json!(as_trimmed(get("savePath").as_ref())));
    obj.insert(
        "url".into(),
        json!(normalize_api_url(&as_string(get("url").as_ref()))),
    );
    obj.insert("key".into(), json!(as_trimmed(get("key").as_ref())));
    obj.insert(
        "searchUrl".into(),
        json!(normalize_search_url(&as_string(get("searchUrl").as_ref()))),
    );
    obj.insert("searchKey".into(), json!(as_trimmed(get("searchKey").as_ref())));
    obj.insert("classes".into(), unique_strings(get("classes").as_ref()));
    obj.insert("courses".into(), unique_strings(get("courses").as_ref()));

    let default_view = as_string(get("defaultView").as_ref());
    let allowed = [
        "view-home",
        "view-main",
        "view-excel-main",
        "view-excel-plan",
        "view-template-use",
    ];
    obj.insert(
        "defaultView".into(),
        json!(if allowed.contains(&default_view.as_str()) {
            default_view
        } else {
            "view-home".to_string()
        }),
    );

    obj.insert(
        "namingVals".into(),
        normalize_name_parts(get("namingVals").as_ref(), ["课题", "", "日期", ""]),
    );
    obj.insert(
        "namingSeps".into(),
        normalize_seps(get("namingSeps").as_ref(), ["-", "-", "-"]),
    );
    obj.insert(
        "excelNamingVals".into(),
        normalize_name_parts(
            get("excelNamingVals").as_ref(),
            ["教师授课日志", "", "日期", ""],
        ),
    );
    obj.insert(
        "excelNamingSeps".into(),
        normalize_seps(get("excelNamingSeps").as_ref(), ["-", "-", "-"]),
    );

    obj.insert("timetable".into(), normalize_timetable(get("timetable").as_ref()));
    obj.insert(
        "expectedStudents".into(),
        normalize_string_map(get("expectedStudents").as_ref(), true),
    );
    obj.insert(
        "customSyllabusRows".into(),
        normalize_array(get("customSyllabusRows").as_ref()),
    );
    obj.insert(
        "customSyllabuses".into(),
        normalize_array(get("customSyllabuses").as_ref()),
    );
    obj.insert(
        "excelPlanMap".into(),
        normalize_object_map(get("excelPlanMap").as_ref()),
    );
    obj.insert(
        "excelDailySettingsMap".into(),
        normalize_object_map(get("excelDailySettingsMap").as_ref()),
    );
    obj.insert(
        "masterContentMap".into(),
        normalize_object_map(get("masterContentMap").as_ref()),
    );
    let custom_template = match get("customTemplateData") {
        Some(v) if v.is_object() => v,
        _ => Value::Null,
    };
    obj.insert("customTemplateData".into(), custom_template);
    obj.insert(
        "customTemplateTitle".into(),
        json!(as_string(get("customTemplateTitle").as_ref())),
    );
    obj.insert(
        "customTemplateDesc".into(),
        json!(as_string(get("customTemplateDesc").as_ref())),
    );
    obj.insert(
        "profession".into(),
        normalize_profession(get("profession").as_ref()),
    );
    obj.insert("templates".into(), normalize_templates(get("templates").as_ref()));

    // server
    let server = obj
        .get("server")
        .and_then(Value::as_object)
        .cloned()
        .unwrap_or_default();
    let port = server
        .get("port")
        .and_then(Value::as_u64)
        .filter(|p| (1024..=65535).contains(p))
        .unwrap_or(DEFAULT_PORT as u64) as u16;
    let protocol = match server.get("protocol").and_then(Value::as_str) {
        Some("http") => "http",
        _ => "https",
    };
    obj.insert(
        "server".into(),
        json!({ "port": port, "protocol": protocol }),
    );

    // app
    let app = obj
        .get("app")
        .and_then(Value::as_object)
        .cloned()
        .unwrap_or_default();
    let mut app_out = Map::new();
    for key in ["autoStart", "closeConfirm", "launchOfficeOnStart", "firstRun"] {
        let default = match key {
            "closeConfirm" => true,
            "firstRun" => true,
            _ => false,
        };
        let value = app.get(key).and_then(Value::as_bool).unwrap_or(default);
        app_out.insert(key.to_string(), Value::Bool(value));
    }
    // 旧版 Office 格式自动转换（默认开启）
    let auto_convert = app.get("autoConvertLegacy").and_then(Value::as_bool).unwrap_or(true);
    app_out.insert("autoConvertLegacy".into(), Value::Bool(auto_convert));
    // 最近打开的模板（"default:lesson" / "custom:tpl_xxx"）
    let mut recent_templates: Vec<String> = Vec::new();
    if let Some(Value::Array(items)) = app.get("recentTemplates") {
        for item in items {
            let text = as_string(Some(item)).trim().to_string();
            if !text.is_empty() && !recent_templates.iter().any(|v| v == &text) {
                recent_templates.push(text);
            }
        }
    }
    recent_templates.truncate(12);
    app_out.insert("recentTemplates".into(), json!(recent_templates));
    // 初始模板覆盖（key → { file?, app?, savePath? }）：可只改保存位置，也可替换文件
    let mut overrides = Map::new();
    if let Some(Value::Object(entries)) = app.get("defaultTemplateOverrides") {
        for (key, entry) in entries {
            let Some(obj) = entry.as_object() else { continue };
            let file = obj.get("file").and_then(Value::as_str).unwrap_or("").trim().to_string();
            let save_path = obj.get("savePath").and_then(Value::as_str).unwrap_or("").trim().to_string();
            if key.trim().is_empty() || (file.is_empty() && save_path.is_empty()) {
                continue;
            }
            let app_name = match obj.get("app").and_then(Value::as_str) {
                Some("excel") => "excel",
                _ => "word",
            };
            let mut out = Map::new();
            out.insert("app".to_string(), json!(app_name));
            if !file.is_empty() {
                out.insert("file".to_string(), json!(file));
            }
            if !save_path.is_empty() {
                out.insert("savePath".to_string(), json!(save_path));
            }
            overrides.insert(key.clone(), Value::Object(out));
        }
    }
    app_out.insert("defaultTemplateOverrides".into(), Value::Object(overrides));

    // 当前活动模板（按 Word / Excel 分开记忆），决定生成文件的保存位置
    let mut active_templates = Map::new();
    for host in ["word", "excel"] {
        let value = match app.get("activeTemplates").and_then(|v| v.get(host)) {
            Some(v) if v.is_object() => v.clone(),
            _ => Value::Null,
        };
        active_templates.insert(host.to_string(), value);
    }
    app_out.insert("activeTemplates".into(), Value::Object(active_templates));

    // 打开初始模板后希望加载项直接进入的页面（打开后由加载项确认清除）
    let open_view = app
        .get("openView")
        .and_then(Value::as_str)
        .map(|v| v.trim().to_string())
        .filter(|v| ["view-main", "view-excel-main", "view-excel-plan"].contains(&v.as_str()))
        .unwrap_or_default();
    app_out.insert(
        "openView".into(),
        if open_view.is_empty() { Value::Null } else { Value::String(open_view) },
    );
    // 最近一次手动输入的 Word / Excel 文件路径（概览页输入框回填）
    for key in ["lastWordPath", "lastExcelPath"] {
        let value = app.get(key).and_then(Value::as_str).unwrap_or("").to_string();
        app_out.insert(key.to_string(), Value::String(value));
    }
    // 最近 3 次打开过的文件路径（概览页下拉记忆）
    for (list_key, last_key) in [("wordPaths", "lastWordPath"), ("excelPaths", "lastExcelPath")] {
        let mut list: Vec<String> = Vec::new();
        if let Some(Value::Array(items)) = app.get(list_key) {
            for item in items {
                let text = as_string(Some(item)).trim().to_string();
                if !text.is_empty() && !list.iter().any(|v| v == &text) {
                    list.push(text);
                }
            }
        }
        if list.is_empty() {
            let last = app.get(last_key).and_then(Value::as_str).unwrap_or("").trim().to_string();
            if !last.is_empty() {
                list.push(last);
            }
        }
        list.truncate(3);
        app_out.insert(list_key.to_string(), json!(list));
    }
    // 模板编辑会话（临时）：打开模板进入编辑时写入，加载项读取后确认清除
    let editing = match app.get("templateEditing") {
        Some(v) if v.is_object() => v.clone(),
        _ => Value::Null,
    };
    app_out.insert("templateEditing".into(), editing);
    obj.insert("app".into(), Value::Object(app_out));

    raw = Value::Object(obj);
    raw
}

/// 对象深合并：对象递归合并，数组与其他类型整体替换。
pub fn deep_merge(base: &mut Value, patch: &Value) {
    match (base, patch) {
        (Value::Object(base_map), Value::Object(patch_map)) => {
            for (key, value) in patch_map {
                match base_map.get_mut(key) {
                    Some(existing) if existing.is_object() && value.is_object() => {
                        deep_merge(existing, value);
                    }
                    _ => {
                        base_map.insert(key.clone(), value.clone());
                    }
                }
            }
        }
        (base_slot, patch_value) => {
            *base_slot = patch_value.clone();
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn normalize_fills_defaults() {
        let cfg = normalize(json!({}));
        assert_eq!(cfg["namingVals"], json!(["课题", "", "日期", ""]));
        assert_eq!(cfg["timetable"].as_array().unwrap().len(), TIMETABLE_DAYS);
        assert_eq!(
            cfg["timetable"][0].as_array().unwrap().len(),
            TIMETABLE_PERIODS
        );
        assert_eq!(cfg["server"]["port"], json!(DEFAULT_PORT));
        assert_eq!(cfg["app"]["closeConfirm"], json!(true));
    }

    #[test]
    fn deep_merge_keeps_unknown_keys() {
        let mut base = json!({"a": {"b": 1, "c": 2}, "list": [1, 2]});
        deep_merge(&mut base, &json!({"a": {"b": 9}, "list": [3]}));
        assert_eq!(base, json!({"a": {"b": 9, "c": 2}, "list": [3]}));
    }

    #[test]
    fn normalize_url_prepends_scheme() {
        assert_eq!(
            normalize_api_url("api.example.com/v1"),
            "https://api.example.com/v1/chat/completions"
        );
        assert_eq!(normalize_api_url(" http://x/y "), "http://x/y");
        assert_eq!(normalize_api_url(""), "");
    }

    #[test]
    fn normalize_url_completes_chat_path() {
        assert_eq!(
            normalize_api_url("https://ai.example.com"),
            "https://ai.example.com/v1/chat/completions"
        );
        assert_eq!(
            normalize_api_url("https://ai.example.com/v1"),
            "https://ai.example.com/v1/chat/completions"
        );
        assert_eq!(
            normalize_api_url("https://ai.example.com/v1/chat/completions"),
            "https://ai.example.com/v1/chat/completions"
        );
        assert_eq!(
            normalize_api_url("\"https://ai.example.com/v1\""),
            "https://ai.example.com/v1/chat/completions"
        );
    }

    #[test]
    fn normalize_timetable_trims_and_expands() {
        let cfg = normalize(json!({"timetable": [[{"course": " 数学 ", "classStr": " 一班 "}]]}));
        assert_eq!(cfg["timetable"][0][0]["course"], json!("数学"));
        assert_eq!(cfg["timetable"][0][0]["classStr"], json!("一班"));
        assert_eq!(cfg["timetable"][4][5]["course"], json!(""));
    }
}
