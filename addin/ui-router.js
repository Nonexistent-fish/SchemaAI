// ========== Office 启动与环境初始化（配置统一来自 SchemaAI 桌面端） ==========
//
// 迁移说明：
//   - 本文件不再包含用户设置 / 课程表 / AI 设置等界面逻辑，这些已迁移到桌面端；
//   - 启动顺序：同步确定宿主 currentHost -> await SchemaConfig.load() -> 归一化 CONFIG
//     -> 刷新状态徽标 -> 按默认视图切换 -> 渲染依赖配置的 UI；
//   - 对可选模块（word.js / excel.js / custom*.js）的函数调用一律带 typeof 保护，
//     即使某个文件缺少对应函数也不会抛错、不会白屏。

var HOST_FALLBACK = { Word: "Word", Excel: "Excel" };
var addinBooted = false;

function getHostTypes() {
    if (typeof Office !== "undefined" && Office && Office.HostType) return Office.HostType;
    // 浏览器直接打开（无 Office.js）时按默认 Word 环境降级，保证页面不白屏
    return HOST_FALLBACK;
}

function detectOfficeHost(fallback) {
    var types = getHostTypes();
    try {
        if (typeof Office !== "undefined" && Office && Office.context) {
            if (Office.context.host) return Office.context.host;
            if (Office.context.diagnostics && Office.context.diagnostics.host) {
                return Office.context.diagnostics.host;
            }
            if (Office.context.requirements && typeof Office.context.requirements.isSetSupported === "function") {
                try { if (Office.context.requirements.isSetSupported("ExcelApi", "1.1")) return types.Excel; } catch (e) { /* ignore */ }
                try { if (Office.context.requirements.isSetSupported("WordApi", "1.1")) return types.Word; } catch (e) { /* ignore */ }
            }
        }
    } catch (error) { /* ignore */ }
    return fallback;
}

function isWordHost() {
    return currentHost === getHostTypes().Word;
}

function isExcelHost() {
    return currentHost === getHostTypes().Excel;
}

function mergeConfig(base, patch) {
    var merged = {};
    var key;
    if (base && typeof base === "object") {
        for (key in base) {
            if (Object.prototype.hasOwnProperty.call(base, key)) merged[key] = base[key];
        }
    }
    if (patch && typeof patch === "object") {
        for (key in patch) {
            if (Object.prototype.hasOwnProperty.call(patch, key)) merged[key] = patch[key];
        }
    }
    return merged;
}

function normalizeStringList(value) {
    if (!Array.isArray(value)) return [];
    return value.filter(function (item) { return item && String(item).trim() !== ""; });
}

function hasFixedLength(value, length) {
    return Array.isArray(value) && value.length === length;
}

function hasCustomTemplateData() {
    var data = CONFIG.customTemplateData;
    return !!(data && data.controlsConfig && typeof data.controlsConfig === "object" &&
        Object.keys(data.controlsConfig).length > 0);
}

// 纯数据归一化：把桌面端返回 / 本地缓存 / 旧版存档统一成加载项可直接使用的 CONFIG
function normalizeConfig(cfg) {
    var config = cfg || CONFIG;

    // 1. 课程库 / 班级库：过滤空串
    config.classes = normalizeStringList(config.classes);
    config.courses = normalizeStringList(config.courses);

    // 2. 文件命名拼装规则（4 个值 + 3 个分隔符）
    if (!hasFixedLength(config.namingVals, 4)) config.namingVals = ["课题", "", "日期", ""];
    if (!hasFixedLength(config.namingSeps, 3)) config.namingSeps = ["-", "-", "-"];
    if (!hasFixedLength(config.excelNamingVals, 4)) config.excelNamingVals = ["教师授课日志", "", "日期", ""];
    if (!hasFixedLength(config.excelNamingSeps, 3)) config.excelNamingSeps = ["-", "-", "-"];

    // 3. 课程表：5 天 × 6 节（兼容旧版每天 5 节的存档自动扩容）
    if (!Array.isArray(config.timetable) || config.timetable.length !== 5) {
        config.timetable = [];
        for (var d = 0; d < 5; d++) {
            var day = [];
            for (var p = 0; p < 6; p++) day.push({ course: "", classStr: "" });
            config.timetable.push(day);
        }
    } else {
        for (var dIdx = 0; dIdx < 5; dIdx++) {
            if (!Array.isArray(config.timetable[dIdx])) config.timetable[dIdx] = [];
            while (config.timetable[dIdx].length < 6) {
                config.timetable[dIdx].push({ course: "", classStr: "" });
            }
        }
    }

    // 4. 其余配置类默认值
    if (!config.expectedStudents) config.expectedStudents = {};
    if (!config.excelDailySettingsMap) config.excelDailySettingsMap = {};
    if (!Array.isArray(config.customSyllabuses)) config.customSyllabuses = [];
    if (!config.excelPlanMap) config.excelPlanMap = {};
    if (!Array.isArray(config.customSyllabusRows)) config.customSyllabusRows = [];

    // 5. 默认启动视图校验：只允许加载项现存的 5 个视图，
    //    并按宿主排除跨端视图；自定义模板视图需要已有模板配置。
    var allowedViews = ["view-home", "view-main", "view-excel-main", "view-excel-plan", "view-template-use"];
    var view = config.defaultView;
    var valid = allowedViews.indexOf(view) !== -1;
    if (valid) {
        if (isExcelHost()) {
            if (view === "view-main") valid = false;
        } else {
            if (view === "view-excel-main" || view === "view-excel-plan") valid = false;
        }
    }
    if (valid && view === "view-template-use" && !hasCustomTemplateData()) valid = false;
    config.defaultView = valid ? view : "view-home";

    return config;
}

// ---------- 状态徽标 ----------
function updateHostBadge() {
    var badge = document.getElementById("host-badge");
    if (!badge) return;
    if (isWordHost()) {
        badge.textContent = "Word";
        badge.className = "host-badge word";
    } else if (isExcelHost()) {
        badge.textContent = "Excel";
        badge.className = "host-badge excel";
    }
}

function updateDesktopBadge() {
    var badge = document.getElementById("desktop-badge");
    if (!badge) return;
    var online = false;
    try {
        if (window.SchemaConfig && typeof window.SchemaConfig.isOnline === "function") {
            online = !!window.SchemaConfig.isOnline();
        }
    } catch (error) {
        online = false;
    }
    badge.textContent = online ? "桌面端已连接" : "桌面端未连接";
    badge.className = online ? "host-badge desktop" : "host-badge desktop offline";
}

// ---------- 宿主专属主页文案 / 卡片 ----------
function applyHostSpecificUI() {
    if (!isExcelHost()) return;
    var titleEl = document.getElementById("primary-tool-title");
    var descEl = document.getElementById("primary-tool-desc");
    if (titleEl) titleEl.innerText = "授课日志";
    if (descEl) descEl.innerText = "自动生成授课日志";

    // Excel 宿主下展示「授课计划」主页卡片
    var planCard = document.getElementById("card-excel-plan");
    if (planCard) planCard.style.display = "block";
}

// ---------- 配置相关 UI 刷新（原 initStorageDeferred 的渲染部分） ----------
function initConfigDependentUI() {
    try {
        if (typeof renderCourseDropdown === "function") renderCourseDropdown();
        if (typeof renderClassDropdown === "function") renderClassDropdown();
        if (typeof renderSavedTemplateCards === "function") renderSavedTemplateCards();
    } catch (error) {
        console.warn("SchemaAI: 配置相关 UI 渲染失败", error);
    }

    var active = document.querySelector(".view-section.active");
    var activeId = active ? active.id : lastRootView;
    try {
        if (activeId === "view-excel-main" && typeof renderExcelDailyForms === "function") {
            renderExcelDailyForms();
        } else if (activeId === "view-excel-plan" && typeof renderExcelPlanView === "function") {
            renderExcelPlanView();
        }
    } catch (error) {
        console.warn("SchemaAI: 当前视图重渲染失败", error);
    }
}

// 兼容 custom.js 对同名函数的调用（删除模板后刷新主页卡片）
function initStorageDeferred() {
    normalizeConfig(CONFIG);
    initConfigDependentUI();
}

// ---------- 桌面端配置同步 ----------
function openDesktopSettings() {
    if (window.SchemaConfig && typeof window.SchemaConfig.focusDesktop === "function") {
        try {
            window.SchemaConfig.focusDesktop();
        } catch (error) {
            console.warn("SchemaAI: 唤起桌面端失败", error);
        }
        return;
    }
    try { alert("请打开 SchemaAI 桌面端"); } catch (error) { /* 忽略 */ }
}

function startConfigSync() {
    if (!window.SchemaConfig || typeof window.SchemaConfig.startSync !== "function") return;
    try {
        window.SchemaConfig.startSync(function (config) {
            CONFIG = mergeConfig(CONFIG, config || {});
            normalizeConfig(CONFIG);
            updateDesktopBadge();

            // 用户正在输入时不重渲染，避免打断输入；配置本身已更新
            var active = document.activeElement;
            var tag = active && active.tagName ? String(active.tagName).toUpperCase() : "";
            if (tag === "INPUT" || tag === "TEXTAREA") return;
            initConfigDependentUI();
        });
    } catch (error) {
        console.warn("SchemaAI: 配置变更订阅失败", error);
    }
}

// ---------- 视图路由 ----------
function switchView(viewId) {
    var target = document.getElementById(viewId);
    if (!target) {
        // 绝不允许白屏：未知视图一律回退主页
        viewId = "view-home";
        target = document.getElementById("view-home");
    }
    if (!target) return;

    if (viewId === "view-home" || viewId === "view-main" || viewId === "view-excel-main" || viewId === "view-excel-plan") {
        lastRootView = viewId;
    }

    document.querySelectorAll(".view-section").forEach(function (el) { el.classList.remove("active"); });
    target.classList.add("active");

    if (viewId === "view-excel-main") {
        if (typeof renderExcelDailyForms === "function") renderExcelDailyForms();
    } else if (viewId === "view-excel-plan") {
        if (typeof renderExcelPlanView === "function") renderExcelPlanView();
    } else if (viewId === "view-home") {
        if (typeof renderSavedTemplateCards === "function") renderSavedTemplateCards();
    }
}

// ---------- 注入加载项专属微调样式 ----------
function injectCustomStyles() {
    if (document.getElementById("schemaai-custom-styles")) return;
    var style = document.createElement("style");
    style.id = "schemaai-custom-styles";
    style.innerHTML = ".image-item .img-delete { opacity: 0; background-color: #ffffff; transition: all 0.2s ease; border-radius: 50%; cursor: pointer; } .image-item:hover .img-delete { opacity: 1; } .image-item .img-delete:hover { background-color: #ff3b30 !important; } .image-item .img-delete:hover svg line { stroke: #ffffff !important; } " +
        ".topic-search-btn { display: none; } " +
        ".topic-item.selected .topic-search-btn { display: flex; align-items: center; justify-content: center; }";
    document.head.appendChild(style);
}

// ---------- 事件绑定 ----------
function initUIEvents() {
    // 桌面端设置入口（主页提示条按钮；顶部图标已移除）
    var openDesktopBtn = document.getElementById("open-desktop-settings");
    if (openDesktopBtn) openDesktopBtn.addEventListener("click", function () { openDesktopSettings(); });

    var cardPrimary = document.getElementById("card-primary-tool");
    if (cardPrimary) {
        cardPrimary.addEventListener("click", function () {
            if (isExcelHost()) {
                switchView("view-excel-main");
            } else {
                if (typeof renderCourseDropdown === "function") renderCourseDropdown();
                if (typeof renderClassDropdown === "function") renderClassDropdown();
                switchView("view-main");
            }
        });
    }

    // Excel 授课计划卡片点击进入
    var cardExcelPlan = document.getElementById("card-excel-plan");
    if (cardExcelPlan) {
        cardExcelPlan.addEventListener("click", function () {
            switchView("view-excel-plan");
        });
    }

    var cardCustom = document.getElementById("card-custom");
    if (cardCustom) {
        cardCustom.addEventListener("click", function () {
            // 进入配置模板页：Word / Excel 各自回填已保存的控件配置
            if (isWordHost() && typeof prepareWordTemplateEditView === "function") {
                prepareWordTemplateEditView();
                return;
            }
            if (isExcelHost() && typeof prepareExcelTemplateEditView === "function") {
                prepareExcelTemplateEditView();
                return;
            }
            if (typeof refreshCustomView === "function") refreshCustomView();
            switchView("view-custom");
        });
    }

    document.querySelectorAll(".nav-back-btn").forEach(function (btn) {
        btn.addEventListener("click", function () { switchView("view-home"); });
    });
}

// ---------- 启动 ----------
async function bootstrapAddin(info) {
    info = info || {};

    // 关键：任何 await 之前先同步确定宿主，后续模块注册的回调依赖它
    currentHost = info.host || detectOfficeHost(getHostTypes().Word);
    updateHostBadge();

    // 1. 从桌面端读取配置（失败时自动回退 localStorage 缓存，不抛异常）
    var remote = null;
    if (window.SchemaConfig && typeof window.SchemaConfig.load === "function") {
        try {
            remote = await window.SchemaConfig.load();
        } catch (error) {
            console.warn("SchemaAI: 读取桌面端配置失败，使用本地缓存/默认值", error);
            remote = null;
        }
    }
    CONFIG = mergeConfig(CONFIG, remote || {});
    normalizeConfig(CONFIG);

    // 模板会话：create → 配置模板页（仅首次）；从模板页打开 → 模板使用页
    var editingSession = (CONFIG.app && CONFIG.app.templateEditing) || null;
    var editingMode = "edit";
    if (editingSession && editingSession.id) {
        editingMode = editingSession.mode === "use" ? "use" : "edit";
        window.__editingTemplateId = editingSession.id;
        window.__templateSessionMode = editingMode;
        if (editingSession.data && typeof editingSession.data === "object") {
            CONFIG.customTemplateData = editingSession.data;
            CONFIG.customTemplateData.templateId = editingSession.id;
            CONFIG.customTemplateTitle = editingSession.data.title || editingSession.name || "";
            CONFIG.customTemplateDesc = editingSession.data.desc || "";
        } else {
            CONFIG.customTemplateData = null;
            CONFIG.customTemplateTitle = editingSession.name || "";
            CONFIG.customTemplateDesc = "";
        }
        if (editingMode === "use") {
            var hasTemplateData = !!(CONFIG.customTemplateData && CONFIG.customTemplateData.controlsConfig && Object.keys(CONFIG.customTemplateData.controlsConfig).length > 0);
            CONFIG.defaultView = hasTemplateData ? "view-template-use" : "view-home";
        } else {
            CONFIG.defaultView = "view-custom";
        }
    }
    // 桌面端打开初始模板时通过 openView 指定加载项落地页（教案生成 / 授课日志 / 授课计划）
    var openViewPending = false;
    if (!(editingSession && editingSession.id) && CONFIG.app && CONFIG.app.openView) {
        var ov = String(CONFIG.app.openView || "");
        if (["view-main", "view-excel-main", "view-excel-plan"].indexOf(ov) !== -1) {
            CONFIG.defaultView = ov;
            openViewPending = true;
        }
    }

    // 2. 刷新桌面端连接徽标与宿主专属主页
    updateDesktopBadge();
    applyHostSpecificUI();

    // 3. 按默认视图进入（switchView 内部对非法视图兜底回主页），再渲染依赖配置的 UI
    if (CONFIG.defaultView === "view-main") {
        try { if (typeof renderCourseDropdown === "function") renderCourseDropdown(); } catch (error) { /* ignore */ }
        try { if (typeof renderClassDropdown === "function") renderClassDropdown(); } catch (error) { /* ignore */ }
    }
    switchView(CONFIG.defaultView || "view-home");
    if (openViewPending) {
        ackTemplateEditSession();
    }
    if (CONFIG.defaultView === "view-custom" && editingSession && editingSession.id && editingMode === "edit") {
        if (typeof prepareTemplateEditView === "function") {
            try { prepareTemplateEditView(); } catch (error) { console.warn("SchemaAI: 模板编辑页初始化失败", error); }
        }
        ackTemplateEditSession();
    } else if (CONFIG.defaultView === "view-template-use" && typeof renderTemplateUseView === "function") {
        try { renderTemplateUseView(); } catch (error) { console.warn("SchemaAI: 自定义模板视图渲染失败", error); }
        if (editingSession && editingSession.id) ackTemplateEditSession();
    } else if (editingSession && editingSession.id) {
        ackTemplateEditSession();
    }
    initConfigDependentUI();

    // 4. 样式与事件绑定
    try { injectCustomStyles(); } catch (error) { console.warn(error); }
    try { initUIEvents(); } catch (error) { console.warn("SchemaAI: 事件绑定失败", error); }
    try {
        if (typeof initDragToLoad === "function") initDragToLoad();
    } catch (error) {
        console.warn("SchemaAI: 拖拽初始化失败", error);
    }

    // 5. 订阅桌面端配置变更（课堂/课程/AI 设置修改后自动同步）
    startConfigSync();
}

// 调整 Office 任务窗格默认宽度（TaskPaneApi 1.1+ 的 Office.extensionLifeCycle.taskpane.setWidth）
// Windows 默认宽度仅 320px，界面偏窄；这里尝试放宽到 480px（受“窗口 50%”上限约束，超限时逐级回退）。
var preferredTaskPaneWidthDone = false;
function applyPreferredTaskPaneWidth() {
    if (preferredTaskPaneWidthDone) return;
    try {
        var api = (typeof Office !== "undefined" && Office && Office.extensionLifeCycle && Office.extensionLifeCycle.taskpane) ? Office.extensionLifeCycle.taskpane : null;
        var supported = !!(api && typeof api.setWidth === "function");
        if (typeof clientLog === "function") {
            clientLog("任务窗格宽度API=" + (supported ? "可用" : "不可用") + " innerWidth=" + (window.innerWidth || 0) + " screen=" + ((window.screen && window.screen.availWidth) || 0));
        }
        if (!supported) return;
        preferredTaskPaneWidthDone = true;
        var screenW = (window.screen && window.screen.availWidth) || 1920;
        var maxByHalf = Math.max(320, Math.floor(screenW * 0.5) - 20);
        var candidates = [480, 440, 400, 360];
        var idx = 0;
        var before = window.innerWidth || 0;
        function attempt() {
            if (idx >= candidates.length) return;
            var target = Math.min(candidates[idx], maxByHalf);
            idx++;
            try {
                api.setWidth(target);
            } catch (e) {
                if (typeof clientLog === "function") clientLog("设置任务窗格宽度异常: " + (e && e.message ? e.message : e), "warn");
                return;
            }
            setTimeout(function () {
                var now = window.innerWidth || 0;
                if (typeof clientLog === "function") clientLog("任务窗格宽度尝试: target=" + target + " before=" + before + " now=" + now);
                if (now >= target - 70) return;
                attempt();
            }, 450);
        }
        attempt();
    } catch (error) { /* ignore */ }
}

function safeBootstrapAddin(info) {
    if (addinBooted) return;
    addinBooted = true;
    applyPreferredTaskPaneWidth();

    var handleError = function (error) {
        console.error("SchemaAI: 加载项初始化失败", error);
        try { switchView("view-home"); } catch (fallbackError) { /* 忽略 */ }
    };
    try {
        var promise = bootstrapAddin(info || {});
        if (promise && typeof promise.catch === "function") promise.catch(handleError);
    } catch (error) {
        handleError(error);
    }
}

function ackTemplateEditSession() {
    try {
        fetch("/api/templates/edit-ack", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: "{}"
        }).catch(function () {});
    } catch (error) { /* ignore */ }
}

(function registerOfficeStartup() {
    var startDefaultEnvironment = function () {
        safeBootstrapAddin({ host: detectOfficeHost(HOST_FALLBACK.Word) });
    };

    if (typeof Office !== "undefined" && Office && typeof Office.onReady === "function") {
        Office.onReady(function (info) {
            var detected = (info && info.host) || detectOfficeHost(currentHost || HOST_FALLBACK.Word);
            applyPreferredTaskPaneWidth();
            // 如果 watchdog 已提前按默认环境启动，这里根据真实宿主做一次修正
            if (addinBooted) {
                if (detected && detected !== currentHost) {
                    currentHost = detected;
                    try { updateHostBadge(); } catch (error) { /* ignore */ }
                    try { applyHostSpecificUI(); } catch (error) { /* ignore */ }
                    try { switchView("view-home"); } catch (error) { /* ignore */ }
                }
                return;
            }
            safeBootstrapAddin({ host: detected });
        });
        // 兜底：Office.js 较慢时先渲染界面，onReady 到达后再按真实宿主修正
        setTimeout(function () {
            if (addinBooted) return;
            console.warn("SchemaAI: Office.onReady 未在预期时间内触发，先按检测到的宿主启动");
            startDefaultEnvironment();
        }, 5000);
        return;
    }

    // 浏览器直接打开（无 Office.js）：按默认环境启动，保证页面可预览、不白屏
    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", startDefaultEnvironment);
    } else {
        setTimeout(startDefaultEnvironment, 0);
    }
})();
