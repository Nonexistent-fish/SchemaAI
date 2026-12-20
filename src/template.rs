//! 生成内嵌 SchemaAI 加载项引用的 Office 工作文档。
//!
//! 背景：通过 `HKCU\...\WEF\Developer` 注册的加载项，Office 只会在「加载项 / 开发人员加载项」
//! 中列出；要让 Word / Excel 打开文档时自动显示「AI 助手」按钮并自动展开任务窗格，
//! 文档本身必须携带 webextension 引用（与官方 office-addin-dev-settings sideload 一致）。
//!
//! 这里以内嵌的标准模板（由官方工具生成）为基础，替换其中的 manifest 版本号后输出到
//! `%APPDATA%\SchemaAI\documents\`，再用 Word / Excel 打开。

use std::io::{Cursor, Read, Write};
use std::path::PathBuf;

use chrono::Local;
use zip::write::SimpleFileOptions;

use crate::addin;
use crate::paths::Paths;
use crate::state::StateStore;

const WORD_TEMPLATE: &[u8] = include_bytes!("../resources/office-templates/word-addin.docx");
const EXCEL_TEMPLATE: &[u8] = include_bytes!("../resources/office-templates/excel-addin.xlsx");

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeDocumentKind {
    Word,
    Excel,
}

impl OfficeDocumentKind {
    pub fn from_str(raw: &str) -> Option<Self> {
        match raw.to_ascii_lowercase().as_str() {
            "word" | "docx" => Some(Self::Word),
            "excel" | "xlsx" => Some(Self::Excel),
            _ => None,
        }
    }

    fn template(self) -> &'static [u8] {
        match self {
            Self::Word => WORD_TEMPLATE,
            Self::Excel => EXCEL_TEMPLATE,
        }
    }

    fn display_name(self) -> &'static str {
        match self {
            Self::Word => "教案",
            Self::Excel => "授课日志",
        }
    }

    fn extension(self) -> &'static str {
        match self {
            Self::Word => "docx",
            Self::Excel => "xlsx",
        }
    }
}

/// 生成一份新的 Office 工作文档，返回文件路径。
pub fn create_working_document(
    paths: &Paths,
    state: &StateStore,
    kind: OfficeDocumentKind,
) -> Result<PathBuf, String> {
    let version = addin::current_version(state);
    let dir = paths.documents_dir();
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建文档目录失败: {e}"))?;

    let stamp = Local::now().format("%Y%m%d-%H%M%S");
    let file_name = format!("SchemaAI {} {}.{}", kind.display_name(), stamp, kind.extension());
    let target = dir.join(&file_name);

    let mut archive = zip::ZipArchive::new(Cursor::new(kind.template()))
        .map_err(|e| format!("读取内置 Office 模板失败: {e}"))?;
    let file = std::fs::File::create(&target).map_err(|e| format!("创建文档失败: {e}"))?;
    let mut writer = zip::ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

    for index in 0..archive.len() {
        let mut entry = archive
            .by_index(index)
            .map_err(|e| format!("读取模板条目失败: {e}"))?;
        let name = entry.name().to_string();
        let mut data = Vec::new();
        entry
            .read_to_end(&mut data)
            .map_err(|e| format!("读取模板内容失败: {e}"))?;

        // 替换 webextension 引用中的 manifest 版本号，保证与已注册 manifest 一致
        if name.to_ascii_lowercase().ends_with("webextension.xml") {
            let text = String::from_utf8_lossy(&data).to_string();
            let patched = replace_reference_version(&text, &version);
            data = patched.into_bytes();
        }

        writer
            .start_file(name, options)
            .map_err(|e| format!("写入文档条目失败: {e}"))?;
        writer
            .write_all(&data)
            .map_err(|e| format!("写入文档内容失败: {e}"))?;
    }
    writer.finish().map_err(|e| format!("保存文档失败: {e}"))?;

    crate::logger::info(format!(
        "已生成内嵌加载项的 Office 文档: {}（manifest 版本 {version}）",
        target.display()
    ));
    Ok(target)
}
/// 打开用户自己的 Word 文档时，确保文档内嵌 SchemaAI 加载项引用，使 Word 打开后自动展开任务窗格。
pub fn ensure_word_addin_document(
    path: &std::path::Path,
    state: &StateStore,
) -> Result<PathBuf, String> {
    ensure_addin_document(path, state, "word", WORD_TEMPLATE, "docx", "Word")
}

/// 打开用户自己的 Excel 文档时，确保文档内嵌 SchemaAI 加载项引用，使 Excel 打开后自动展开任务窗格。
pub fn ensure_excel_addin_document(
    path: &std::path::Path,
    state: &StateStore,
) -> Result<PathBuf, String> {
    ensure_addin_document(path, state, "xl", EXCEL_TEMPLATE, "xlsx", "Excel")
}

fn ensure_addin_document(
    path: &std::path::Path,
    state: &StateStore,
    prefix: &str,
    template: &[u8],
    extension: &str,
    label: &str,
) -> Result<PathBuf, String> {
    if !path.is_file() {
        return Ok(path.to_path_buf());
    }
    let path_extension = path
        .extension()
        .map(|value| value.to_string_lossy().to_ascii_lowercase())
        .unwrap_or_default();
    if path_extension != extension {
        return Ok(path.to_path_buf());
    }

    let bytes = std::fs::read(path).map_err(|e| format!("读取文档失败: {e}"))?;
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes))
        .map_err(|e| format!("文档不是有效的 {extension}: {e}"))?;
    let mut entries: Vec<(String, Vec<u8>)> = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive
            .by_index(index)
            .map_err(|e| format!("读取文档条目失败: {e}"))?;
        let name = entry.name().to_string();
        let mut data = Vec::new();
        entry
            .read_to_end(&mut data)
            .map_err(|e| format!("读取文档内容失败: {e}"))?;
        entries.push((name, data));
    }

    let version = addin::current_version(state);
    let part_prefix = format!("{prefix}/webextensions/");

    // 已经是我们当前版本的标准引用时直接复用，避免每次打开都重写文件
    if let Some((_, webext)) = entries
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(&format!("{part_prefix}webextension.xml")))
    {
        let text = String::from_utf8_lossy(webext).to_string();
        let taskpane_ok = entries
            .iter()
            .find(|(name, _)| name.eq_ignore_ascii_case(&format!("{part_prefix}taskpanes.xml")))
            .map(|(_, data)| {
                String::from_utf8_lossy(data).contains("visibility=\"1\"")
            })
            .unwrap_or(false);
        let no_other_webext = !entries.iter().any(|(name, _)| {
            let lower = name.to_ascii_lowercase();
            lower.starts_with(&part_prefix.to_ascii_lowercase())
                && lower.contains("webextension")
                && !lower.ends_with("webextension.xml")
                && !lower.contains("/_rels/")
        });
        if text.contains(addin::ADDIN_ID)
            && text.contains(&format!("version=\"{version}\""))
            && taskpane_ok
            && no_other_webext
        {
            return Ok(path.to_path_buf());
        }
    }

    // 归一化：移除旧加载项部件，写入当前 SchemaAI 加载项引用
    let prefix_lower = part_prefix.to_ascii_lowercase();
    entries.retain(|(name, _)| !name.to_ascii_lowercase().starts_with(&prefix_lower));
    let taskpanes = read_template_entry(template, &format!("{part_prefix}taskpanes.xml"))?;
    let taskpanes_rels = read_template_entry(
        template,
        &format!("{part_prefix}_rels/taskpanes.xml.rels"),
    )?;
    let webextension = read_template_entry(template, &format!("{part_prefix}webextension.xml"))?;
    let webextension =
        replace_reference_version(&String::from_utf8_lossy(&webextension), &version).into_bytes();
    entries.push((format!("{part_prefix}taskpanes.xml"), taskpanes));
    entries.push((
        format!("{part_prefix}_rels/taskpanes.xml.rels"),
        taskpanes_rels,
    ));
    entries.push((format!("{part_prefix}webextension.xml"), webextension));

    for (name, data) in entries.iter_mut() {
        if name.eq_ignore_ascii_case("[Content_Types].xml") {
            let text = String::from_utf8_lossy(data).to_string();
            *data = ensure_content_type_overrides(&text, prefix).into_bytes();
        }
        if name.eq_ignore_ascii_case("_rels/.rels") {
            let text = String::from_utf8_lossy(data).to_string();
            *data = ensure_root_webextension_relationship(&text, prefix).into_bytes();
        }
    }

    write_zip_entries(path, &entries)?;
    crate::logger::info(format!(
        "已为用户 {label} 文档写入加载项引用（打开后自动展开任务窗格）: {}",
        path.display()
    ));
    Ok(path.to_path_buf())
}

fn read_template_entry(template: &[u8], name: &str) -> Result<Vec<u8>, String> {
    let mut archive = zip::ZipArchive::new(Cursor::new(template))
        .map_err(|e| format!("读取内置模板失败: {e}"))?;
    let mut entry = archive
        .by_name(name)
        .map_err(|e| format!("模板缺少部件 {name}: {e}"))?;
    let mut data = Vec::new();
    entry
        .read_to_end(&mut data)
        .map_err(|e| format!("读取模板部件失败: {e}"))?;
    Ok(data)
}

fn ensure_content_type_overrides(xml: &str, prefix: &str) -> String {
    let mut out = strip_xml_tags_containing(xml, "<Override", "webextensions");
    let taskpanes = format!("/{prefix}/webextensions/taskpanes.xml");
    let webextension = format!("/{prefix}/webextensions/webextension.xml");
    let overrides = [
        (taskpanes, "application/vnd.ms-office.webextensiontaskpanes+xml"),
        (webextension, "application/vnd.ms-office.webextension+xml"),
    ];
    for (part, content_type) in overrides {
        let tag = format!(r#"<Override PartName="{part}" ContentType="{content_type}" />"#);
        out = out.replace("</Types>", &format!("{tag}</Types>"));
    }
    out
}

/// 删除 XML 中包含指定关键字的标签（用于清理旧加载项声明）。
fn strip_xml_tags_containing(xml: &str, tag_start: &str, keyword: &str) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(position) = rest.find(tag_start) {
        out.push_str(&rest[..position]);
        let tail = &rest[position..];
        let end = tail.find('>').map(|i| i + 1).unwrap_or(tail.len());
        let tag = &tail[..end];
        if !tag.contains(keyword) {
            out.push_str(tag);
        }
        rest = &tail[end..];
    }
    out.push_str(rest);
    out
}

fn ensure_root_webextension_relationship(xml: &str, prefix: &str) -> String {
    let mut out = strip_xml_tags_containing(xml, "<Relationship", "webextensiontaskpanes");
    let relationship = format!(
        r#"<Relationship Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="/{prefix}/webextensions/taskpanes.xml" Id="RSchemaAIAddinTaskpanes" />"#
    );
    out = out.replace("</Relationships>", &format!("{relationship}</Relationships>"));
    out
}

fn write_zip_entries(target: &std::path::Path, entries: &[(String, Vec<u8>)]) -> Result<(), String> {
    let temp = target.with_extension("schemaai.tmp");
    {
        let file = std::fs::File::create(&temp).map_err(|e| format!("创建临时文档失败: {e}"))?;
        let mut writer = zip::ZipWriter::new(file);
        let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for (name, data) in entries {
            writer
                .start_file(name.clone(), options)
                .map_err(|e| format!("写入文档条目失败: {e}"))?;
            writer
                .write_all(data)
                .map_err(|e| format!("写入文档内容失败: {e}"))?;
        }
        writer.finish().map_err(|e| format!("保存文档失败: {e}"))?;
    }

    // 第一次修改前备份原文件（.bak），避免注入失败损坏用户文档
    let backup = {
        let mut name = target.as_os_str().to_os_string();
        name.push(".bak");
        PathBuf::from(name)
    };
    if !backup.exists() {
        std::fs::copy(target, &backup).map_err(|e| format!("备份原文档失败: {e}"))?;
    }
    std::fs::copy(&temp, target).map_err(|e| format!("替换文档失败: {e}"))?;
    let _ = std::fs::remove_file(&temp);
    Ok(())
}

fn replace_reference_version(xml: &str, version: &str) -> String {    // 形如：<we:reference id="..." version="1.0.1.0" store="developer" storeType="Registry" />
    let mut result = String::with_capacity(xml.len() + 8);
    let mut rest = xml;
    while let Some(pos) = rest.find("we:reference ") {
        let (head, tail) = rest.split_at(pos);
        result.push_str(head);
        let segment_end = tail.find('>').map(|i| i + 1).unwrap_or(tail.len());
        let segment = &tail[..segment_end];
        let patched = replace_attribute(segment, "version", version);
        result.push_str(&patched);
        rest = &tail[segment_end..];
    }
    result.push_str(rest);
    result
}

fn replace_attribute(segment: &str, attribute: &str, value: &str) -> String {
    let needle = format!("{attribute}=\"");
    if let Some(start) = segment.find(&needle) {
        let value_start = start + needle.len();
        if let Some(relative_end) = segment[value_start..].find('"') {
            let value_end = value_start + relative_end;
            let mut out = String::new();
            out.push_str(&segment[..value_start]);
            out.push_str(value);
            out.push_str(&segment[value_end..]);
            return out;
        }
    }
    segment.to_string()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn patch_version_attribute() {
        let xml = r#"<we:reference id="a1" version="1.0.1.0" store="developer" storeType="Registry" />"#;
        let patched = replace_reference_version(xml, "1.0.7.0");
        assert!(patched.contains(r#"version="1.0.7.0""#));
        assert!(!patched.contains("1.0.1.0"));
    }

    #[test]
    fn templates_are_valid_zip() {
        for bytes in [WORD_TEMPLATE, EXCEL_TEMPLATE] {
            let archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("模板应为合法 zip");
            assert!(archive.len() > 3);
        }
    }

    #[test]
    fn inject_addin_reference_into_plain_docx() {
        let temp_dir = std::env::temp_dir().join(format!("schemaai-tpl-test-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&temp_dir);
        std::fs::create_dir_all(&temp_dir).expect("创建临时目录");
        let doc_path = temp_dir.join("plain.docx");

        // 从内置模板构造一个不含加载项部件的普通 docx
        let mut source = zip::ZipArchive::new(Cursor::new(WORD_TEMPLATE)).expect("模板 zip");
        {
            let file = std::fs::File::create(&doc_path).expect("创建文档");
            let mut writer = zip::ZipWriter::new(file);
            let options =
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
            for index in 0..source.len() {
                let mut entry = source.by_index(index).expect("读取条目");
                let name = entry.name().to_string();
                if name.contains("webextensions") {
                    continue;
                }
                let mut data = Vec::new();
                entry.read_to_end(&mut data).expect("读取内容");
                writer.start_file(name, options).expect("写条目");
                writer.write_all(&data).expect("写内容");
            }
            writer.finish().expect("完成文档");
        }

        let state = StateStore::load(temp_dir.join("state.json"));
        ensure_word_addin_document(&doc_path, &state).expect("注入加载项引用");

        let bytes = std::fs::read(&doc_path).expect("读取注入后的文档");
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("注入后应为合法 zip");
        assert!(archive.by_name("word/webextensions/webextension.xml").is_ok());
        assert!(archive.by_name("word/webextensions/taskpanes.xml").is_ok());
        let mut content_types = String::new();
        archive
            .by_name("[Content_Types].xml")
            .expect("content types")
            .read_to_string(&mut content_types)
            .expect("读取 content types");
        assert!(content_types.contains("webextensiontaskpanes"));
        let mut root_rels = String::new();
        archive
            .by_name("_rels/.rels")
            .expect("root rels")
            .read_to_string(&mut root_rels)
            .expect("读取 root rels");
        assert!(root_rels.contains("webextensiontaskpanes"));
        let _ = std::fs::remove_dir_all(&temp_dir);
    }
}
