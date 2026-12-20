// =====================================================================
// SchemaAI 桌面端配置客户端（config-client.js）
// 加载顺序：core.js 之后、ui-router.js 之前（Home.html 底部脚本区）。
//
// 职责：
//   1. 通过本机桌面端 API（与页面同源，相对路径 /api/*）读取/写入配置，
//      桌面端是用户设置、课程表、AI 设置的唯一权威来源；
//   2. localStorage['schema_config'] 仅作为全量离线缓存（启动失败时回退）；
//   3. 运行时数据（授课日志表单、模板配置等）防抖回写桌面端，离线暂存、联网补发；
//   4. 通过 SSE 订阅配置变更，实时把最新配置推给加载项。
//
// 约束：纯前端、无第三方依赖；所有请求都有超时（AbortController）与 try/catch，
//       除 saveDocument（失败必须抛错，便于调用方回退到文件选择器）外不向调用方抛异常。
// =====================================================================
(function (global) {
    "use strict";

    var CACHE_KEY = "schema_config";
    var API_CONFIG = "/api/config";
    var API_SAVE_FILE = "/api/save-file";
    var API_FOCUS = "/api/app/focus";
    var API_EVENTS = "/api/events";
    var API_IMAGES = "/api/images/search";
    var API_AI_CHAT = "/api/ai/chat";

    var LOAD_TIMEOUT = 2500;        // 启动读取配置：2.5s 内必须拿到结果
    var PATCH_TIMEOUT = 5000;       // 配置写入
    var SAVE_FILE_TIMEOUT = 60000;  // 文档保存（含 base64 大文件）
    var FOCUS_TIMEOUT = 3000;       // 唤起桌面端窗口
    var RUNTIME_DEBOUNCE = 800;     // 运行时数据防抖保存间隔

    // 只回写桌面端的运行时/会话数据键（用户设置类配置由桌面端负责写入）
    var RUNTIME_KEYS = [
        "excelDailySettingsMap",
        "masterContentMap",
        "customSyllabusRows",
        "customSyllabuses",
        "excelPlanMap",
        "customTemplateData",
        "customTemplateTitle",
        "customTemplateDesc"
    ];

    var state = {
        online: false,     // 最近一次与桌面端通信是否成功
        config: null,      // 最近一次成功同步的配置（桌面端响应或本地缓存）
        lastSync: 0        // 最近一次成功同步的时间戳
    };

    var runtimeBuffer = {};        // 防抖窗口内累积的运行时补丁
    var runtimeTimer = null;
    var pendingRuntimePatch = null; // 离线期间暂存、待联网补发的运行时补丁
    var syncSource = null;          // 当前 EventSource 实例

    /* ----------------------------- 基础工具 ----------------------------- */

    function isPlainObject(value) {
        return !!value && typeof value === "object" && !Array.isArray(value);
    }

    function hasKeys(value) {
        if (!isPlainObject(value)) return false;
        for (var key in value) {
            if (Object.prototype.hasOwnProperty.call(value, key)) return true;
        }
        return false;
    }

    function mergeObjects(base, patch) {
        var out = {};
        var key;
        if (isPlainObject(base)) {
            for (key in base) {
                if (Object.prototype.hasOwnProperty.call(base, key)) out[key] = base[key];
            }
        }
        if (isPlainObject(patch)) {
            for (key in patch) {
                if (Object.prototype.hasOwnProperty.call(patch, key)) out[key] = patch[key];
            }
        }
        return out;
    }

    function errorText(error) {
        if (!error) return "未知错误";
        return error.message ? String(error.message) : String(error);
    }

    function readCache() {
        try {
            var raw = global.localStorage ? global.localStorage.getItem(CACHE_KEY) : null;
            if (!raw) return null;
            var parsed = JSON.parse(raw);
            return isPlainObject(parsed) ? parsed : null;
        } catch (error) {
            console.warn("SchemaConfig: 本地配置缓存解析失败", error);
            return null;
        }
    }

    function writeCache(config) {
        if (!isPlainObject(config)) return;
        try {
            global.localStorage.setItem(CACHE_KEY, JSON.stringify(config));
        } catch (error) {
            console.warn("SchemaConfig: 本地配置缓存写入失败（可能超出配额）", error);
        }
    }

    // 兼容两种响应形态：{ ok, rev, config: {...} } 或直接返回配置对象
    function extractConfig(payload) {
        if (!isPlainObject(payload)) return null;
        if (isPlainObject(payload.config)) return payload.config;
        var copy = {};
        for (var key in payload) {
            if (!Object.prototype.hasOwnProperty.call(payload, key)) continue;
            if (key === "ok" || key === "rev" || key === "error") continue;
            copy[key] = payload[key];
        }
        return hasKeys(copy) ? copy : null;
    }

    // fetch + AbortController 超时控制（所有网络请求的统一入口）
    function timeoutFetch(url, options, timeoutMs) {
        var requestOptions = {};
        var key;
        options = options || {};
        for (key in options) {
            if (Object.prototype.hasOwnProperty.call(options, key)) requestOptions[key] = options[key];
        }

        var controller = null;
        if (typeof AbortController !== "undefined") {
            controller = new AbortController();
            requestOptions.signal = controller.signal;
        }

        var requestPromise = fetch(url, requestOptions);
        if (!controller) return requestPromise;

        var limit = timeoutMs || 4000;
        return new Promise(function (resolve, reject) {
            var timer = setTimeout(function () {
                try { controller.abort(); } catch (error) { /* 忽略 */ }
                reject(new Error("请求超时（" + limit + "ms）"));
            }, limit);
            requestPromise.then(function (response) {
                clearTimeout(timer);
                resolve(response);
            }, function (error) {
                clearTimeout(timer);
                reject(error);
            });
        });
    }

    async function readJsonText(response) {
        var text = await response.text();
        if (!text) return {};
        return JSON.parse(text);
    }

    /* --------------------------- 运行时补丁同步 --------------------------- */

    function buildRuntimePatch(config) {
        var patch = {};
        if (!isPlainObject(config)) return patch;
        RUNTIME_KEYS.forEach(function (key) {
            if (Object.prototype.hasOwnProperty.call(config, key) && typeof config[key] !== "undefined") {
                patch[key] = config[key];
            }
        });
        return patch;
    }

    function queuePendingRuntime(patchData) {
        if (!hasKeys(patchData)) return;
        pendingRuntimePatch = pendingRuntimePatch
            ? mergeObjects(pendingRuntimePatch, patchData)
            : mergeObjects({}, patchData);
    }

    function sendRuntimePatch(patchData) {
        if (!hasKeys(patchData)) return;
        if (!state.online) {
            queuePendingRuntime(patchData);
            return;
        }
        patch(patchData).then(function (ok) {
            if (ok) {
                flushPendingRuntime();
            } else {
                queuePendingRuntime(patchData);
            }
        });
    }

    // 联网后补发离线期间暂存的运行时数据
    function flushPendingRuntime() {
        if (!state.online || !pendingRuntimePatch) return;
        var payload = pendingRuntimePatch;
        pendingRuntimePatch = null;
        patch(payload).then(function (ok) {
            if (!ok) queuePendingRuntime(payload);
        });
    }

    /* ------------------------------ 对外 API ------------------------------ */

    async function load() {
        try {
            var response = await timeoutFetch(API_CONFIG, {
                method: "GET",
                headers: { "Accept": "application/json" },
                cache: "no-store"
            }, LOAD_TIMEOUT);
            if (!response.ok) throw new Error("HTTP " + response.status);
            var data = await readJsonText(response);
            var config = extractConfig(data);
            if (!config) throw new Error("配置响应为空");

            state.config = config;
            state.online = true;
            state.lastSync = Date.now();
            writeCache(config);
            flushPendingRuntime();
            return config;
        } catch (error) {
            // 桌面端未启动 / 超时 / 响应异常：回退到本地缓存，不向调用方抛异常
            console.warn("SchemaConfig: 桌面端配置不可用，回退到本地缓存（" + errorText(error) + "）");
            state.online = false;
            var cached = readCache();
            state.config = cached;
            return cached;
        }
    }

    function get() {
        return state.config;
    }

    function isOnline() {
        return !!state.online;
    }

    async function patch(patchData) {
        var payload = isPlainObject(patchData) ? patchData : {};
        try {
            var response = await timeoutFetch(API_CONFIG, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ config: payload })
            }, PATCH_TIMEOUT);
            if (!response.ok) throw new Error("HTTP " + response.status);
            var data = await readJsonText(response);
            var config = extractConfig(data);
            if (!config) throw new Error("配置响应格式异常");

            state.config = config;
            state.online = true;
            state.lastSync = Date.now();
            writeCache(config);
            return true;
        } catch (error) {
            console.warn("SchemaConfig: 配置写入失败（" + errorText(error) + "）");
            state.online = false;
            return false;
        }
    }

    // 运行时数据防抖保存：缓存立即写，网络请求合并到 800ms 后
    function saveRuntime(config) {
        var source = isPlainObject(config) ? config : (isPlainObject(state.config) ? state.config : {});
        writeCache(source);

        var runtimePatch = buildRuntimePatch(source);
        // 本地状态同步更新，保证离线期间读取一致
        state.config = mergeObjects(state.config || {}, runtimePatch);

        runtimeBuffer = mergeObjects(runtimeBuffer, runtimePatch);
        if (runtimeTimer) clearTimeout(runtimeTimer);
        runtimeTimer = setTimeout(function () {
            runtimeTimer = null;
            var payload = runtimeBuffer;
            runtimeBuffer = {};
            sendRuntimePatch(payload);
        }, RUNTIME_DEBOUNCE);
    }

    // 课程/班级库追加（供 word.js 的“写入课程/班级库”复用）
    async function addToLibrary(key, value) {
        var listKey = key === "classes" ? "classes" : (key === "courses" ? "courses" : "");
        if (!listKey) return [];

        if (!isPlainObject(state.config)) state.config = {};
        var text = (value === null || typeof value === "undefined") ? "" : String(value).trim();
        var list = Array.isArray(state.config[listKey]) ? state.config[listKey].slice() : [];
        if (!text || list.indexOf(text) !== -1) return list;

        list.push(text);
        // 无论在线与否，先更新本地数组
        state.config[listKey] = list;

        var patchData = {};
        patchData[listKey] = list;
        var ok = await patch(patchData);
        if (!ok) return list;

        var latest = isPlainObject(state.config) && Array.isArray(state.config[listKey])
            ? state.config[listKey]
            : list;
        return latest;
    }

    // 文档保存：桌面端写入配置的保存目录；失败抛 Error 由调用方回退
    // 自动配图搜索（由桌面端执行，返回 base64 DataURL 列表）
    async function searchImages(query, count) {
        try {
            var response = await timeoutFetch(API_IMAGES, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ query: String(query || ""), count: count || 2 })
            }, 45000);
            if (!response.ok) throw new Error("HTTP " + response.status);
            var data = await readJsonText(response);
            state.online = true;
            state.lastSync = Date.now();
            if (!data || data.ok !== true) {
                return { ok: false, error: (data && data.error) || "图片搜索失败", images: [] };
            }
            return { ok: true, images: data.images || [] };        } catch (error) {
            state.online = false;
            return { ok: false, error: errorText(error), images: [] };
        }
    }

    // AI 对话统一走桌面端后端（避免 Office WebView2 跨域限制）
    async function chat(payload) {
        var body = payload || {};
        var timeoutMs = 180000;
        if (typeof body.timeoutSecs === "number" && body.timeoutSecs >= 5) {
            timeoutMs = Math.max(15000, body.timeoutSecs * 1000 + 15000);
        }
        var requestBody = {
            model: body.model || (state.config && state.config.model) || "",
            url: body.url || (state.config && state.config.url) || "",
            key: typeof body.key === "string" ? body.key : ((state.config && state.config.key) || ""),
            messages: body.messages || [],
            temperature: typeof body.temperature === "number" ? body.temperature : 0.6,
            max_tokens: body.max_tokens || 16384
        };
        if (typeof body.timeoutSecs === "number" && body.timeoutSecs >= 5) {
            requestBody.timeoutSecs = body.timeoutSecs;
        }
        var response;
        try {
            response = await timeoutFetch(API_AI_CHAT, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify(requestBody)
            }, timeoutMs);
        } catch (error) {
            throw new Error("无法连接桌面端 SchemaAI：" + errorText(error));
        }
        var data = await readJsonText(response);
        if (!response.ok || (data && data.ok === false)) {
            throw new Error((data && data.error) || ("AI 请求失败 (HTTP " + response.status + ")"));
        }
        if (data && data.data && (data.data.choices || data.data.error)) {
            return data.data;
        }
        return data;
    }

    async function saveDocument(fileName, base64) {
        var response;
        try {
            response = await timeoutFetch(API_SAVE_FILE, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    fileName: String(fileName || ""),
                    base64: String(base64 || "")
                })
            }, SAVE_FILE_TIMEOUT);
        } catch (error) {
            throw new Error("桌面端保存失败：" + errorText(error));
        }

        var data = {};
        try {
            data = await readJsonText(response);
        } catch (error) {
            data = {};
        }
        if (!response.ok || !isPlainObject(data) || data.ok === false || !data.path) {
            var message = (isPlainObject(data) && data.error) ? data.error : ("HTTP " + response.status);
            throw new Error("桌面端保存失败：" + message);
        }
        return { ok: true, path: data.path };
    }

    // 唤起桌面端窗口（设置页宿主）；page 可选：profile / timetable / ai / addin / about
    async function focusDesktop(page) {
        try {
            var body = "{}";
            if (page) body = JSON.stringify({ page: String(page) });
            var response = await timeoutFetch(API_FOCUS, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: body
            }, FOCUS_TIMEOUT);
            if (!response.ok) throw new Error("HTTP " + response.status);
            return true;
        } catch (error) {
            try { global.alert("请打开 SchemaAI 桌面端"); } catch (alertError) { /* 忽略 */ }
            return false;
        }
    }

    function notifyConfig(onConfig, config) {
        if (typeof onConfig !== "function") return;
        try {
            onConfig(config);
        } catch (error) {
            console.error("SchemaConfig: onConfig 回调执行异常", error);
        }
    }

    // 订阅桌面端配置变更（EventSource 自带断线重连）
    function startSync(onConfig) {
        if (typeof EventSource === "undefined") {
            console.warn("SchemaConfig: 当前环境不支持 EventSource，配置变更不会实时同步");
            return null;
        }
        if (syncSource) {
            try { syncSource.close(); } catch (error) { /* 忽略 */ }
        }
        try {
            syncSource = new EventSource(API_EVENTS);
        } catch (error) {
            console.warn("SchemaConfig: 配置变更订阅失败", error);
            return null;
        }

        syncSource.onopen = function () {
            var wasOffline = !state.online;
            state.online = true;
            if (wasOffline) {
                // 断线重连成功：重新拉取配置（同时会补发离线暂存的运行时数据）
                load().then(function (config) {
                    if (config) notifyConfig(onConfig, config);
                });
            } else {
                flushPendingRuntime();
            }
        };

        syncSource.onmessage = function (event) {
            var payload = null;
            try {
                payload = JSON.parse(event.data);
            } catch (error) {
                return;
            }
            if (!payload || payload.type !== "config") return;
            load().then(function (config) {
                if (config) notifyConfig(onConfig, config);
            });
        };

        syncSource.onerror = function () {
            // EventSource 会自动重连；这里只标记离线状态
            state.online = false;
        };

        return syncSource;
    }

    function blobToBase64(blob) {
        return new Promise(function (resolve, reject) {
            try {
                var reader = new FileReader();
                reader.onload = function () {
                    var result = reader.result ? String(reader.result) : "";
                    var commaIndex = result.indexOf(",");
                    resolve(commaIndex >= 0 ? result.slice(commaIndex + 1) : result);
                };
                reader.onerror = function () {
                    reject(reader.error || new Error("读取文件失败"));
                };
                reader.onabort = function () {
                    reject(new Error("读取文件已取消"));
                };
                reader.readAsDataURL(blob);
            } catch (error) {
                reject(error);
            }
        });
    }

    global.SchemaConfig = {
        state: state,
        load: load,
        get: get,
        isOnline: isOnline,
        patch: patch,
        saveRuntime: saveRuntime,
        addToLibrary: addToLibrary,
        saveDocument: saveDocument,
        focusDesktop: focusDesktop,
        startSync: startSync,
        blobToBase64: blobToBase64,
        searchImages: searchImages,
        chat: chat
    };
})(typeof window !== "undefined" ? window : this);
