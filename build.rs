// 为 Windows 可执行文件写入图标与版本信息。
// 说明：MinGW 的 windres 不支持中文路径，这里先把图标复制到 OUT_DIR（ASCII 构建目录）再编译。
fn main() {
    let mut res = winresource::WindowsResource::new();

    let out_dir = std::path::PathBuf::from(std::env::var("OUT_DIR").unwrap_or_default());
    let source_icon = std::path::PathBuf::from("resources/icon.ico");
    let mut icon_path = source_icon.clone();
    if source_icon.is_file() {
        let target_icon = out_dir.join("schemaai-icon.ico");
        if std::fs::copy(&source_icon, &target_icon).is_ok() {
            icon_path = target_icon;
        }
    }
    if icon_path.is_file() {
        res.set_icon(icon_path.to_str().unwrap_or("resources/icon.ico"));
    }

    res.set("ProductName", "SchemaAI");
    res.set("FileDescription", "SchemaAI 桌面端");
    res.set("CompanyName", "SchemaAI");
    res.set("LegalCopyright", "Copyright (c) SchemaAI");
    res.set("OriginalFilename", "SchemaAI.exe");
    if let Err(err) = res.compile() {
        // 图标资源不是关键路径：即使失败也继续构建。
        println!("cargo:warning=无法写入 Windows 资源: {err}");
    }
}
