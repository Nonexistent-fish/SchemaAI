# 架构说明

## 1. 总览

```
┌─────────────────────────────── 本机 127.0.0.1 ───────────────────────────────┐
│                                                                              │
│   ┌──────────────────────┐        ┌────────────────────────────────────┐     │
│   │  SchemaAI 桌面端      │  IPC   │  本机 HTTPS 服务 (localhost:3000)  │     │
│   │  (Rust + WebView2)   │◄──────►│  /  →  Office 加载项静态资源       │     │
│   │                      │  HTTP  │  /app → 桌面端界面                │     │
│   │  · 配置中心           │        │  /api → 配置 / 加载项 / Office API │     │
│   │  · 加载项安装器       │        │  SSE   → 配置变更推送              │     │
│   │  · 证书管理           │        └──────────────┬─────────────────────┘     │
│   └──────────────────────┘                       │ HTTPS (受信任本机证书)     │
│                                                  │                           │
│                          ┌───────────────────────▼───────────────────────┐   │
│                          │  Word / Excel Office 加载项任务窗格 (WebView2)  │  │
│                          │  填写内容要求 → AI → 写入文档 → 保存到目录      │  │
│                          └───────────────────────────────────────────────┘   │
└──────────────────────────────────────────────────────────────────────────────┘
```

- 桌面端界面本身也从本机服务加载（`https://localhost:3000/app/index.html`），因此与 Office
  加载项**同源**，可直接复用 `addin/Home.css` 的设计令牌与组件，视觉完全统一；
- 所有静态资源通过 `rust-embed` 内嵌进 exe；debug 构建时从源码目录实时读取，便于热更新；
- 配置的唯一权威来源是程序目录下的 `data\config.json`，桌面端与加载项通过 HTTP API 读写。

## 2. Rust 桌面端模块

| 模块 | 职责 |
| --- | --- |
| `main.rs` | 单实例、证书初始化、启动本机服务、自动安装加载项、创建窗口与 WebView2、事件循环 |
| `http.rs` | 手写 HTTP/1.1 服务：静态资源路由、API 分发、SSE 长连接；TLS 由 native-tls(SChannel) 承载 |
| `api.rs` | 桌面端 API：配置读写、加载项安装/卸载/清缓存、Office 启动/关闭/新文档、保存文件、目录选择、开机自启、退出 |
| `config.rs` | 配置中心：JSON 持久化、深合并、字段归一化（与旧版 localStorage 存档兼容）、变更事件 |
| `tls.rs` | 首启生成本机根 CA + localhost 证书（PowerShell 调用 Windows PKI），CA 导入当前用户根存储；到期前自动续期 |
| `addin.rs` | manifest 模板渲染/版本管理/指纹比对、`WEF\Developer` 注册表安装与诊断、旧可信目录检测 |
| `office.rs` | 注册表 App Paths 定位 Word/Excel、`tasklist` 进程检测、启动/强制关闭、Office 加载项缓存清理 |
| `template.rs` | 以内嵌模板生成内嵌 webextension 引用的 Word/Excel 文档（patch manifest 版本号） |
| `winui.rs` | 单实例互斥体、唤起已有窗口、文件夹选择、消息框、开机自启 |
| `events.rs` | 进程内事件总线（向 SSE 连接广播配置/加载项状态变更） |
| `state.rs` | 运行状态（证书指纹、manifest 版本/指纹、最近端口等） |

## 3. 配置模型与同步

`config.json` 顶层字段与旧版加载项 `localStorage['schema_config']` 完全兼容，新增
`server` / `app` 两组桌面端配置：

```
teacher, major, model, url, key, classes[], courses[], defaultView,
namingVals[4], namingSeps[3], excelNamingVals[4], excelNamingSeps[3],
timetable[5][6] ({course, classStr}), expectedStudents{},
savePath, customSyllabusRows[], excelDailySettingsMap{}, masterContentMap{},
customTemplateData, server{port, protocol}, app{autoStart, closeConfirm, firstRun}
```

同步规则：

- **桌面端**只写入设置类字段（PATCH 局部合并），不影响加载项运行时数据；
- **加载项**的 `saveStorage()` 只回写运行时字段（`excelDailySettingsMap`、`masterContentMap`、
  `customSyllabusRows`、`customTemplateData` 等），不会覆盖桌面端设置；
- 任意一方写入后，服务端 `rev + 1` 并通过 SSE 广播；对端收到后重新拉取配置并刷新界面；
- 加载项同时把全量配置缓存到 `localStorage['schema_config']`，桌面端未启动时可降级使用缓存
  （正常使用要求桌面端保持运行，因为页面本身由桌面端托管）。

## 4. Office 加载项自动安装机制

采用微软官方开发工具（`office-addin-dev-settings`）相同的机制：

1. 渲染 `manifest/manifest.template.xml`，替换本机服务 URL 与版本号，写入
   程序目录 `data\addin\manifest.xml`；
2. 向 `HKCU\Software\Microsoft\Office\16.0\WEF\Developer` 写入
   `值名 = manifest <Id>`、`数据 = manifest 绝对路径`（REG_SZ），**当前用户，无需管理员**；
3. Office（Word/Excel 16.x）启动时读取该键，即可在「加载项 / 开发人员加载项」中看到 SchemaAI；
4. manifest 内容（端口/URL 等）变化时自动递增版本号并重写，避免 Office 使用旧缓存；
5. 提供「清理 Office 缓存」「重新安装」「卸载」等维护能力。

> 注意：Office 对「开发人员加载项」默认只在其加载项面板中列出。为了让任意文档打开即出现
> 「AI 助手」按钮与任务窗格，桌面端提供 **「打开 Word/Excel 工作文档」**：生成一份内嵌
> webextension 引用的文档（与官方 `sideload` 相同的做法），打开后面板自动展开，另存后持续有效。

## 5. 数据目录（便携）

所有运行数据默认保存在**程序所在目录**的 `data\` 下，不写入 C 盘用户目录：

```
<程序目录>\data\
├─ config.json      配置（唯一权威来源）
├─ state.json       证书指纹、manifest 版本等运行状态
├─ logs\            按天滚动的日志
├─ certs\           本机 HTTPS 证书（PFX + CA）
├─ addin\           已安装的 Office 加载项 manifest
├─ documents\       生成的 Word / Excel 工作文档
└─ webview2\        WebView2 用户数据（避免在程序目录生成 <exe>.WebView2）
```

若程序目录不可写（例如放在 Program Files），自动回退到 `%APPDATA%\SchemaAI`；旧版数据首次
启动时自动迁移。

## 6. 本机 HTTPS 与安全

- Office 加载项 `SourceLocation` **必须为 HTTPS**，因此使用自签名证书；
- 首次启动通过 PowerShell（Windows PKI）生成「根 CA + localhost 证书」，根 CA 通过
  `certutil -user -addstore Root` 导入**当前用户**受信任根存储，无需管理员；
- 证书 SAN 同时包含 `localhost` 与 `127.0.0.1`；有效期 5 年，到期前 30 天自动重新生成；
- 服务只监听回环地址（`127.0.0.1` / `::1`），不对外网暴露；
- API Key 保存在本机 `config.json` 中，不上传任何第三方；Office 加载项通过同源 API 读取。

## 7. 加载项（Office 侧）改动摘要

- 删除「用户设置 / 课程表 / AI 设置」界面（`view-user`、`view-settings`、`view-add-*`）及相关逻辑；
- 新增 `addin/config-client.js`：读取/写入桌面端配置，SSE 实时同步，离线缓存，文档保存 API；
- `ui-router.js` 重写：先确定宿主 → `await SchemaConfig.load()` → 归一化配置 → 路由；
- 加载项只保留：主页模板选择、教案生成（Word）、授课日志/授课计划（Excel）、自定义模板；
- 保存按钮优先调用桌面端 `/api/save-file` 写入用户配置的保存目录，失败时回退到浏览器另存；
- 课程/班级输入自动收录进桌面端课程库/班级库。

## 8. 桌面端 API 一览

| 方法 | 路径 | 说明 |
| --- | --- | --- |
| GET | `/api/health` | 综合状态（服务/Office/加载项/证书） |
| GET / POST | `/api/config` | 读取配置 / PATCH 局部更新 |
| GET | `/api/events` | SSE 配置与加载项事件 |
| GET | `/api/addin/status`、`/api/addin/diagnostics` | 加载项状态 / 诊断信息 |
| POST | `/api/addin/install`、`/uninstall`、`/clear-cache`、`/legacy/remove` | 安装/卸载/清缓存/清理旧共享目录注册 |
| GET / POST | `/api/office/status`、`/api/office/launch`、`/api/office/close`、`/api/office/new-document`、`/api/office/open`（按路径打开或新建） | Office 协同 |
| GET | `/api/recent-files` | 最近生成/保存的 Office 文件列表 |
| POST | `/api/ai/test` | 真实测试 AI 接口连通性（发送一句话并校验回复） |
| POST | `/api/ai/chat` | 代理加载项的 AI 对话请求（规避 WebView2 跨域限制） |
| POST | `/api/images/search` | 自动配图搜索（Bing 图片，返回 base64 DataURL） |
| POST | `/api/save-file` | 保存加载项导出的文档到配置目录 |
| POST | `/api/dialog/folder`、`/api/open-path`、`/api/open-url` | 系统对话框与打开目录/链接 |
| POST | `/api/app/focus`（可带 `page` 深链接）、`/api/app/quit`、`/api/app/autostart` | 桌面端控制 |
