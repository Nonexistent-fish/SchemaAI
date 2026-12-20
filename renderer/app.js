/* =========================================================
   SchemaAI 桌面端交互逻辑
   - 与 Rust 主进程通过本机 HTTP API 通信（http(s)://localhost:<port>/api/*）
   - 配置自动保存（防抖），并通过 SSE 与 Office 加载项实时同步
   ========================================================= */

'use strict';

const state = {
    page: 'overview',
    cfg: null,
    health: null,
    appInfo: null,
    addinStatus: null,
    diagnostics: null,
    recentFiles: [],
    namingHost: 'word',
    pendingPatch: null,
    saveTimer: null,
    draggedCell: null,
    editingProfession: null,
    settingsTab: 'general',
    newTemplatePath: '',
    openingTemplate: false,
    editingTemplateFile: null,
    pollTimer: null,
    sse: null
};

const PAGE_META = {
    overview: { title: '概览' },
    profile: { title: '用户设置' },
    timetable: { title: '课程表' },
    templates: { title: '模板' },
    ai: { title: '设置' },
    about: { title: '关于' }
};

const DEFAULT_TEMPLATES = [
    { key: 'lesson', name: '教案生成', app: 'word', thumb: '/app/thumbs/lesson.png' },
    { key: 'log', name: '授课日志', app: 'excel', thumb: '/app/thumbs/log.png' },
    { key: 'plan', name: '授课计划', app: 'excel', thumb: '/app/thumbs/plan.png' }
];

const NAMING_OPTIONS = {
    word: ['无', '课题', '授课教师', '日期', '教学目的'],
    excel: ['无', '教师授课日志', '授课计划进度表', '授课专业', '授课教师', '日期']
};

const DEFAULT_VIEW_OPTIONS = [
    { id: 'view-home', name: '主页' },
    { id: 'view-main', name: '教案生成（Word）' },
    { id: 'view-excel-main', name: '授课日志（Excel）' },
    { id: 'view-excel-plan', name: '授课计划（Excel）' },
    { id: 'view-template-use', name: '自定义模板' }
];

const DAY_NAMES = ['周一', '周二', '周三', '周四', '周五'];

/* ------------------------- 基础工具 ------------------------- */

const $ = (selector, root) => (root || document).querySelector(selector);
const $$ = (selector, root) => Array.from((root || document).querySelectorAll(selector));

function clone(value) {
    return JSON.parse(JSON.stringify(value));
}

function deepMerge(target, patch) {
    if (!patch || typeof patch !== 'object' || Array.isArray(patch)) return patch;
    const out = target && typeof target === 'object' && !Array.isArray(target) ? target : {};
    Object.keys(patch).forEach((key) => {
        const value = patch[key];
        if (value && typeof value === 'object' && !Array.isArray(value) && out[key] && typeof out[key] === 'object' && !Array.isArray(out[key])) {
            deepMerge(out[key], value);
        } else {
            out[key] = value;
        }
    });
    return out;
}

function escapeHtml(text) {
    return String(text == null ? '' : text)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

function timeLabel() {
    const d = new Date();
    return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
}

let toastTimer = null;
function toast(message) {
    const el = $('#toast');
    if (!el) return;
    el.textContent = message;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), 2600);
}

async function api(path, method, body) {
    const options = { method: method || 'GET', headers: {} };
    if (body !== undefined) {
        options.headers['Content-Type'] = 'application/json';
        options.body = JSON.stringify(body);
    }
    const response = await fetch(path, options);
    const text = await response.text();
    let data = {};
    try {
        data = text ? JSON.parse(text) : {};
    } catch (err) {
        throw new Error('服务返回了非 JSON 数据');
    }
    if (!response.ok || data.ok === false) {
        throw new Error(data.error || ('请求失败 (HTTP ' + response.status + ')'));
    }
    return data;
}

/* ------------------------- 配置读写 ------------------------- */

function setSaveState(kind, text) {
    const el = $('#save-state');
    if (!el) return;
    el.className = 'save-state' + (kind && kind !== 'idle' ? ' ' + kind : '');
    el.textContent = text || (kind === 'saving' ? '保存中…' : kind === 'saved' ? '已自动保存 ' + timeLabel() : kind === 'error' ? '保存失败' : '已同步');
}

function patchConfig(patch) {
    if (!state.cfg) return;
    deepMerge(state.cfg, patch);
    state.pendingPatch = state.pendingPatch ? deepMerge(clone(state.pendingPatch), patch) : clone(patch);
    setSaveState('saving');
    clearTimeout(state.saveTimer);
    state.saveTimer = setTimeout(flushSave, 400);
}

async function flushSave() {
    if (!state.pendingPatch) return;
    const patch = state.pendingPatch;
    state.pendingPatch = null;
    try {
        const res = await api('/api/config', 'POST', { config: patch });
        state.cfg = res.config;
        setSaveState('saved');
    } catch (err) {
        state.pendingPatch = state.pendingPatch ? deepMerge(clone(patch), state.pendingPatch) : patch;
        setSaveState('error');
        toast('保存失败：' + err.message);
    }
}

window.addEventListener('beforeunload', () => {
    if (state.pendingPatch) {
        try {
            const blob = new Blob([JSON.stringify({ config: state.pendingPatch })], { type: 'application/json' });
            navigator.sendBeacon('/api/config', blob);
        } catch (err) { /* ignore */ }
    }
});

/* ------------------------- 数据加载 ------------------------- */

async function loadHealth() {
    try {
        state.health = await api('/api/health');
    } catch (err) {
        state.health = null;
    }
    renderStatusLight();
}

async function loadConfig() {
    try {
        const res = await api('/api/config');
        state.cfg = res.config;
    } catch (err) {
        toast('读取配置失败：' + err.message);
    }
}

async function loadAppInfo() {
    try {
        state.appInfo = await api('/api/app/info');
    } catch (err) {
        state.appInfo = null;
    }
}

async function loadAddinDiagnostics() {
    try {
        state.diagnostics = await api('/api/addin/diagnostics');
        state.addinStatus = state.diagnostics.addin;
    } catch (err) {
        state.diagnostics = null;
    }
}

async function loadRecentFiles() {
    try {
        const res = await api('/api/recent-files');
        state.recentFiles = res.files || [];
    } catch (err) {
        state.recentFiles = [];
    }
}

async function loadAll() {
    await Promise.all([loadHealth(), loadConfig(), loadAppInfo()]);
    await loadRecentFiles();
    renderAll();
    loadAddinDiagnostics().then(() => {
        if (state.page === 'ai') renderAiPage();
        renderStatusLight();
    });
}

/* ------------------------- 页面切换 ------------------------- */

function switchPage(page) {
    if (page === 'addin') page = 'ai';
    if (!PAGE_META[page]) page = 'overview';
    if (page === 'timetable' && !timetableAvailable()) page = 'overview';
    state.page = page;
    syncSidebarForProfession();
    $$('.nav-item').forEach((item) => item.classList.toggle('active', item.dataset.page === page));
    $$('.page').forEach((section) => section.classList.toggle('active', section.dataset.page === page));
    const meta = PAGE_META[page];
    $('#page-title').textContent = page === 'timetable' ? timetableDisplayName() : meta.title;
    $('#main').scrollTop = 0;
    renderPage(page);
    if (page === 'ai') {
        loadAddinDiagnostics().then(() => {
            if (state.page === 'ai') {
                renderAddinPage();
                renderStatusLight();
            }
        });
    }
}

function renderPage(page) {
    switch (page) {
        case 'overview': renderOverview(); break;
        case 'profile': renderProfile(); break;
        case 'timetable': renderTimetable(); break;
        case 'templates': renderTemplatesPage(); break;
        case 'ai': renderAiPage(); break;
        case 'about': renderAboutPage(); break;
        default: break;
    }
}

function renderAll() {
    syncSidebarForProfession();
    renderStatusLight();
    renderPage(state.page);
}

/* ------------------------- 顶部加载项状态灯 ------------------------- */

function renderStatusLight() {
    const light = $('#addin-status-light');
    if (!light) return;
    const health = state.health;
    if (!health) {
        light.className = 'status-light fault';
        light.title = '故障：无法连接本机服务';
        return;
    }
    const server = health.server || {};
    const addin = health.addin || {};
    const office = health.office || {};
    const cert = health.cert || {};
    if (!server.tls || cert.trusted === false || addin.manifestExists === false) {
        light.className = 'status-light fault';
        light.title = '故障：HTTPS 服务或加载项注册异常（详见日志）';
        return;
    }
    if (!addin.installed) {
        light.className = 'status-light fault';
        light.title = '故障：Office 加载项未注册（详见日志）';
        return;
    }
    const running = !!(office.anyRunning || addin.officeRunning);
    if (running) {
        light.className = 'status-light running';
        light.title = '运行中：Office 已启动';
    } else {
        light.className = 'status-light idle';
        light.title = '空闲：等待打开 Word / Excel';
    }
}

/* ------------------------- 概览页 ------------------------- */

function sanitizePathInput(value) {
    let text = String(value == null ? '' : value).trim();
    // 去掉从资源管理器/网页复制时自带的成对引号
    for (let i = 0; i < 3; i++) {
        const before = text;
        text = text.replace(/^["'“”‘’\s]+|["'“”‘’\s]+$/g, '');
        if (text === before) break;
    }
    return text;
}

function fileKind(app) {
    if (app === 'word') return { className: 'word', label: 'W' };
    if (app === 'excel') return { className: 'excel', label: 'X' };
    return { className: 'other', label: 'F' };
}

function renderRecentFiles() {
    const container = $('#recent-files');
    if (!container) return;
    const files = state.recentFiles || [];
    if (files.length === 0) {
        container.innerHTML = '<p class="empty-hint">—</p>';
        return;
    }
    container.innerHTML = files
        .map((file, index) => {
            const kind = fileKind(file.app);
            return '<div class="recent-row" data-index="' + index + '">' +
                '<span class="recent-file-icon ' + kind.className + '">' + kind.label + '</span>' +
                '<span class="recent-main">' +
                '  <span class="recent-name">' + escapeHtml(file.name) + '</span>' +
                '  <span class="recent-meta">' + escapeHtml(file.modifiedLabel || '') + ' · ' + escapeHtml(file.dir || '') + '</span>' +
                '</span>' +
                '<button class="recent-folder" data-folder="' + escapeHtml(file.dir || '') + '" title="打开所在文件夹">' +
                '  <svg viewBox="0 0 24 24"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"></path></svg>' +
                '</button>' +
                '</div>';
        })
        .join('');

    container.querySelectorAll('.recent-row').forEach((row) => {
        row.addEventListener('click', (event) => {
            if (event.target.closest('.recent-folder')) return;
            const file = state.recentFiles[Number(row.dataset.index)];
            if (file) openRecentFile(file);
        });
    });
    container.querySelectorAll('.recent-folder').forEach((button) => {
        button.addEventListener('click', async (event) => {
            event.stopPropagation();
            try {
                await api('/api/open-path', 'POST', { path: button.dataset.folder || '' });
            } catch (err) {
                toast('打开目录失败：' + err.message);
            }
        });
    });
}

async function openRecentFile(file) {
    const app = file.app || (file.ext === 'xlsx' || file.ext === 'xls' ? 'excel' : 'word');
    try {
        await api('/api/office/open', 'POST', { app: app, path: file.path });
        loadRecentFiles().then(() => { if (state.page === 'overview') renderRecentFiles(); }).catch(() => {});
    } catch (err) {
        toast('打开失败：' + err.message);
    }
}

function renderOverview() {
    renderRecentFiles();
    renderOverviewTemplates();
    renderPathHistoryMenus();
    const cfg = state.cfg || {};
    const appCfg = cfg.app || {};
    const wordInput = $('#word-path-input');
    const excelInput = $('#excel-path-input');
    // 只在首次渲染时回填，避免轮询/重渲染把用户正在填写的路径改掉
    if (wordInput && wordInput.dataset.prefilled !== '1') {
        wordInput.value = appCfg.lastWordPath || '';
        wordInput.dataset.prefilled = '1';
    }
    if (excelInput && excelInput.dataset.prefilled !== '1') {
        excelInput.value = appCfg.lastExcelPath || '';
        excelInput.dataset.prefilled = '1';
    }
    const savePathInput = $('#setting-save-path');
    if (savePathInput && savePathInput.dataset.prefilled !== '1') {
        savePathInput.value = cfg.savePath || '';
        savePathInput.dataset.prefilled = '1';
    }
}
function renderPathHistoryMenus() {
    const cfg = state.cfg || {};
    const appCfg = cfg.app || {};
    [['word-path-menu', appCfg.wordPaths], ['excel-path-menu', appCfg.excelPaths]].forEach(([id, list]) => {
        const menu = $('#' + id);
        if (!menu) return;
        const items = Array.isArray(list) ? list.filter((item) => item && String(item).trim()).slice(0, 3) : [];
        if (items.length === 0) {
            menu.innerHTML = '<div class="path-history-empty">暂无最近路径</div>';
            return;
        }
        menu.innerHTML = items
            .map((path) => '<button type="button" class="path-history-item" title="' + escapeHtml(path) + '" data-path="' + escapeHtml(path) + '">' + escapeHtml(path) + '</button>')
            .join('');
    });
}

/* ------------------------- 用户设置页 ------------------------- */

function ensureCfgDefaults() {
    const cfg = state.cfg || {};
    ['classes', 'courses'].forEach((key) => {
        if (!Array.isArray(cfg[key])) cfg[key] = [];
    });
    if (!cfg.expectedStudents || typeof cfg.expectedStudents !== 'object') cfg.expectedStudents = {};
    if (!cfg.profession || typeof cfg.profession !== 'object') cfg.profession = { activeId: 'teacher', items: [] };
    if (!Array.isArray(cfg.profession.items)) cfg.profession.items = [];
    if (!cfg.profession.items.some((item) => item && item.type === 'teacher')) {
        cfg.profession.items.unshift({ id: 'teacher', name: '教师', type: 'teacher' });
    }
    cfg.profession.items.forEach((item) => {
        if (!item || typeof item !== 'object') return;
        if (item.type === 'teacher') { item.id = 'teacher'; item.name = '教师'; }
        if (!Array.isArray(item.fields)) item.fields = [];
        if (!Array.isArray(item.modules)) item.modules = [];
    });
    if (!cfg.profession.items.some((item) => item.id === cfg.profession.activeId)) {
        cfg.profession.activeId = 'teacher';
    }
    if (!Array.isArray(cfg.templates)) cfg.templates = [];
    return cfg;
}

function activeProfession() {
    const cfg = ensureCfgDefaults();
    const items = cfg.profession.items;
    return items.find((item) => item.id === cfg.profession.activeId) || items[0];
}

function isTeacherProfession() {
    return activeProfession().type === 'teacher';
}

function timetableAvailable() {
    const item = activeProfession();
    return item.type === 'teacher' || !!item.enableTimetable;
}

function timetableDisplayName() {
    const item = activeProfession();
    if (item.type === 'teacher') return '课程表';
    return (item.timetableName || '').trim() || '时间表';
}

function syncSidebarForProfession() {
    const nav = $('#nav-timetable');
    if (!nav) return;
    const show = timetableAvailable();
    nav.style.display = show ? '' : 'none';
    const label = nav.querySelector('.nav-label');
    if (label) label.textContent = show ? timetableDisplayName() : '课程表';
}

const PROF_EDIT_SVG = '<svg viewBox="0 0 24 24"><path d="M12 20h9"></path><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"></path></svg>';
const PROF_TRASH_SVG = '<svg viewBox="0 0 24 24"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path><line x1="10" y1="11" x2="10" y2="17"></line><line x1="14" y1="11" x2="14" y2="17"></line></svg>';

function customFieldRowHtml(field) {
    return '<div class="custom-field-row" data-field-row>' +
        '<input type="text" class="cf-label" placeholder="输入框名称" value="' + escapeHtml((field && field.label) || '') + '" />' +
        '<input type="text" class="cf-value" placeholder="内容" value="' + escapeHtml((field && field.value) || '') + '" />' +
        '<button type="button" class="row-remove-btn" data-action="remove-custom-row" title="删除">×</button>' +
        '</div>';
}

function customModuleHtml(module) {
    const fields = module && Array.isArray(module.fields) ? module.fields : [];
    return '<div class="card custom-module">' +
        '<div class="module-head">' +
        '<input type="text" class="module-name" placeholder="模块名称" value="' + escapeHtml((module && module.name) || '') + '" />' +
        '<button type="button" class="btn-secondary module-remove-btn" data-action="remove-module">删除模块</button>' +
        '</div>' +
        '<div class="custom-fields module-fields">' + fields.map(customFieldRowHtml).join('') + '</div>' +
        '<button type="button" class="btn-secondary" data-action="add-module-field">＋ 添加输入框</button>' +
        '</div>';
}

function renderCustomProfession(item, editing) {
    const name = escapeHtml(item.name || '自定义职业');
    const fields = Array.isArray(item.fields) ? item.fields : [];
    const modules = Array.isArray(item.modules) ? item.modules : [];
    if (!editing) {
        let html = '<div class="card"><h2 class="card-title">基本信息</h2>' +
            '<div class="key-value"><span class="kv-key">职业名称</span><span class="kv-value">' + name + '</span></div>' +
            '<div class="key-value"><span class="kv-key">姓名</span><span class="kv-value">' + escapeHtml(item.personName || '—') + '</span></div>' +
            fields.map((f) => '<div class="key-value"><span class="kv-key">' + escapeHtml(f.label || '输入框') + '</span><span class="kv-value">' + escapeHtml(f.value || '—') + '</span></div>').join('') +
            '</div>';
        modules.forEach((m, index) => {
            html += '<div class="card"><h2 class="card-title">' + escapeHtml(m.name || ('模块 ' + (index + 1))) + '</h2>' +
                (Array.isArray(m.fields) ? m.fields : []).map((f) => '<div class="key-value"><span class="kv-key">' + escapeHtml(f.label || '输入框') + '</span><span class="kv-value">' + escapeHtml(f.value || '—') + '</span></div>').join('') +
                '</div>';
        });
        html += '<div class="card"><h2 class="card-title">时间表</h2>' +
            '<div class="key-value"><span class="kv-key">开启时间表</span><span class="kv-value">' + (item.enableTimetable ? '已开启' : '未开启') + '</span></div>' +
            (item.enableTimetable ? '<div class="key-value"><span class="kv-key">时间表名称</span><span class="kv-value">' + escapeHtml(item.timetableName || '时间表') + '</span></div>' : '') +
            '</div>' +
            '<p class="field-hint">点击职业名称旁的编辑图标可修改该职业设置。</p>';
        return html;
    }
    return '<div class="card"><h2 class="card-title">基本信息</h2>' +
        '<div class="form-row">' +
        '<div class="input-group"><label for="custom-profession-name">职业名称</label><input type="text" id="custom-profession-name" value="' + name + '" placeholder="例如：摄影师 / 设计师" /></div>' +
        '<div class="input-group"><label for="custom-person-name">姓名</label><input type="text" id="custom-person-name" value="' + escapeHtml(item.personName || '') + '" placeholder="姓名" /></div>' +
        '</div>' +
        '<div class="custom-fields" id="custom-fields">' + fields.map(customFieldRowHtml).join('') + '</div>' +
        '<button type="button" class="btn-secondary" data-action="add-custom-field">＋ 添加输入框</button>' +
        '</div>' +
        '<div id="custom-modules">' + modules.map(customModuleHtml).join('') + '</div>' +
        '<div class="custom-modules-actions"><button type="button" class="btn-secondary" data-action="add-module">＋ 添加模块</button></div>' +
        '<div class="card"><h2 class="card-title">时间表</h2>' +
        '<div class="input-group toggle-group"><label for="custom-enable-timetable">开启时间表</label><label class="switch"><input type="checkbox" id="custom-enable-timetable"' + (item.enableTimetable ? ' checked' : '') + ' /><span class="slider round"></span></label></div>' +
        '<div class="input-group" id="custom-timetable-name-wrap" style="' + (item.enableTimetable ? '' : 'display:none;') + '"><label for="custom-timetable-name">时间表名称</label><input type="text" id="custom-timetable-name" value="' + escapeHtml(item.timetableName || '时间表') + '" placeholder="时间表" /></div>' +
        '</div>' +
        '<div class="editor-actions"><button type="button" class="btn-primary" data-action="save-profession">保存</button><button type="button" class="btn-secondary" data-action="cancel-profession">取消</button></div>';
}

function renderProfile() {
    const cfg = ensureCfgDefaults();
    const prof = cfg.profession;
    const active = activeProfession();
    const editingId = state.editingProfession;

    const list = $('#profession-list');
    if (list) {
        list.innerHTML = prof.items.map((item) => {
            const isActive = item.id === active.id;
            const isCustom = item.type !== 'teacher';
            return '<div class="profession-pill' + (isActive ? ' active' : '') + '">' +
                '<button type="button" class="profession-name-btn" data-action="select-profession" data-id="' + escapeHtml(item.id) + '">' + escapeHtml(item.name || '未命名职业') + '</button>' +
                '<button type="button" class="profession-icon-btn" data-action="edit-profession" data-id="' + escapeHtml(item.id) + '" title="编辑">' + PROF_EDIT_SVG + '</button>' +
                (isCustom ? '<button type="button" class="profession-icon-btn danger" data-action="delete-profession" data-id="' + escapeHtml(item.id) + '" title="删除">' + PROF_TRASH_SVG + '</button>' : '') +
                '</div>';
        }).join('') +
        '<button type="button" class="profession-pill add-profession-btn" data-action="add-profession" title="新建自定义职业">' +
        '<svg viewBox="0 0 24 24"><line x1="12" y1="5" x2="12" y2="19"></line><line x1="5" y1="12" x2="19" y2="12"></line></svg><span>自定义</span></button>';
    }

    const teacherWrap = $('#teacher-profile');
    const customWrap = $('#custom-profile');
    const teacherActions = $('#teacher-edit-actions');
    if (active.type === 'teacher') {
        if (teacherWrap) teacherWrap.style.display = '';
        if (customWrap) { customWrap.style.display = 'none'; customWrap.innerHTML = ''; }
        if (teacherActions) teacherActions.style.display = editingId === 'teacher' ? 'flex' : 'none';
        const teacher = $('#setting-teacher');
        const major = $('#setting-major');
        if (teacher && document.activeElement !== teacher) teacher.value = cfg.teacher || '';
        if (major && document.activeElement !== major) major.value = cfg.major || '';
        renderLibraryChips('course-chips', allCourses(), 'course', new Set(cfg.courses));
        renderLibraryChips('class-chips', allClasses(), 'class', new Set(cfg.classes));
        renderExpectedStudents();
    } else {
        if (teacherWrap) teacherWrap.style.display = 'none';
        if (customWrap) {
            customWrap.style.display = '';
            customWrap.innerHTML = renderCustomProfession(active, editingId === active.id);
        }
    }
    syncSidebarForProfession();
}

function renderLibraryChips(containerId, items, kind, savedSet) {
    const container = $('#' + containerId);
    if (!container) return;
    if (!items || items.length === 0) {
        container.innerHTML = '<span class="empty-hint" style="padding:0;">—</span>';
        return;
    }
    container.innerHTML = items
        .map((item) => {
            const fromTimetable = savedSet && !savedSet.has(item);
            const cls = 'chip' + (fromTimetable ? ' chip-auto' : '');
            const title = fromTimetable ? '来自课程表（删除会同时清空课程表对应条目）' : '删除';
            return '<span class="' + cls + '" title="' + escapeHtml(title) + '">' + escapeHtml(item) +
                '<button type="button" data-kind="' + kind + '" data-value="' + escapeHtml(item) + '" title="删除">×</button></span>';
        })
        .join('');
}

function addLibraryItem(kind, value) {
    const cfg = ensureCfgDefaults();
    const text = (value || '').trim();
    if (!text) return;
    const list = kind === 'course' ? cfg.courses : cfg.classes;
    const merged = kind === 'course' ? allCourses() : allClasses();
    if (merged.indexOf(text) !== -1) {
        toast(kind === 'course' ? '课程已存在' : '班级已存在');
        renderProfile();
        return;
    }
    list.push(text);
    if (kind === 'class' && cfg.expectedStudents[text] === undefined) cfg.expectedStudents[text] = '';
    patchConfig(kind === 'course' ? { courses: list } : { classes: list, expectedStudents: cfg.expectedStudents });
    toast(kind === 'course' ? '已添加课程' : '已添加班级');
    renderProfile();
    renderTimetableExpectedIfVisible();
}

function removeLibraryItem(kind, value) {
    const cfg = ensureCfgDefaults();
    const usedInTimetable = kind === 'course'
        ? timetableCourses().indexOf(value) !== -1
        : timetableClasses().indexOf(value) !== -1;
    if (usedInTimetable) {
        const label = kind === 'course' ? '课程' : '班级';
        if (!confirm('「' + value + '」仍在课程表中使用，删除后将同时清空课程表里的对应条目，确定继续吗？')) return;
    }
    const timetable = clone(cfg.timetable || []);
    (timetable || []).forEach((day) => {
        (day || []).forEach((cell) => {
            if (!cell) return;
            if (kind === 'course' && (cell.course || '').trim() === value) cell.course = '';
            if (kind === 'class' && (cell.classStr || '').trim() === value) cell.classStr = '';
        });
    });
    if (kind === 'course') {
        cfg.courses = cfg.courses.filter((item) => item !== value);
        patchConfig({ courses: cfg.courses, timetable: timetable });
    } else {
        cfg.classes = cfg.classes.filter((item) => item !== value);
        const stillUsed = timetableClassesFrom(timetable).indexOf(value) !== -1;
        if (!stillUsed) delete cfg.expectedStudents[value];
        patchConfig({ classes: cfg.classes, timetable: timetable, expectedStudents: cfg.expectedStudents });
    }
    renderProfile();
    if (state.page === 'timetable') renderTimetable();
    renderTimetableExpectedIfVisible();
}

function timetableCourses() {
    return timetableCoursesFrom((state.cfg || {}).timetable);
}

function timetableCoursesFrom(timetable) {
    const seen = [];
    ((timetable) || []).forEach((day) => {
        (day || []).forEach((cell) => {
            const course = (cell && cell.course ? cell.course : '').trim();
            if (course && seen.indexOf(course) === -1) seen.push(course);
        });
    });
    return seen;
}

function allCourses() {
    const cfg = ensureCfgDefaults();
    const out = [];
    (cfg.courses || []).forEach((course) => { if (course && out.indexOf(course) === -1) out.push(course); });
    timetableCourses().forEach((course) => { if (out.indexOf(course) === -1) out.push(course); });
    return out;
}

function allClasses() {
    const cfg = ensureCfgDefaults();
    const out = [];
    (cfg.classes || []).forEach((cls) => { if (cls && out.indexOf(cls) === -1) out.push(cls); });
    timetableClasses().forEach((cls) => { if (out.indexOf(cls) === -1) out.push(cls); });
    return out;
}

function timetableClassesFrom(timetable) {
    const seen = [];
    ((timetable) || []).forEach((day) => {
        (day || []).forEach((cell) => {
            const cls = (cell && cell.classStr ? cell.classStr : '').trim();
            if (cls && seen.indexOf(cls) === -1) seen.push(cls);
        });
    });
    return seen;
}

function timetableClasses() {
    return timetableClassesFrom((state.cfg || {}).timetable);
}

function renderExpectedStudents() {
    const cfg = ensureCfgDefaults();
    const classes = allClasses();
    const containers = [$('#expected-students-container'), $('#expected-students-container-tt')];
    let added = false;
    classes.forEach((cls) => {
        if (cfg.expectedStudents[cls] === undefined) {
            cfg.expectedStudents[cls] = '';
            added = true;
        }
    });
    containers.forEach((container) => {
        if (!container) return;
        if (classes.length === 0) {
            container.innerHTML = '';
            return;
        }
        container.innerHTML = classes
            .map((cls) => {
                const value = cfg.expectedStudents[cls] == null ? '' : cfg.expectedStudents[cls];
                return '<div class="expected-item"><label title="' + escapeHtml(cls) + '">' + escapeHtml(cls) + '</label>' +
                    '<input type="number" min="0" data-class="' + escapeHtml(cls) + '" value="' + escapeHtml(value) + '"></div>';
            })
            .join('');
    });
    const empty = $('#expected-empty');
    if (empty) empty.style.display = classes.length === 0 ? 'block' : 'none';
    if (added) patchConfig({ expectedStudents: cfg.expectedStudents });
}

function renderTimetableExpectedIfVisible() {
    if (state.page === 'timetable' || state.page === 'profile') renderExpectedStudents();
}

/* ------------------------- 课程表页 ------------------------- */

function renderTimetable() {
    const container = $('#timetable-container');
    if (!container) return;
    const cfg = ensureCfgDefaults();
    const customMode = !isTeacherProfession();
    const titleEl = $('#page-title');
    if (titleEl && state.page === 'timetable') titleEl.textContent = timetableDisplayName();
    const expectedCard = $('#timetable-expected-card');
    if (expectedCard) expectedCard.style.display = customMode ? 'none' : '';
    let html = "<table class='timetable'><tr>" + (customMode ? '' : "<th style='width: 56px;'></th>");
    DAY_NAMES.forEach((day) => { html += '<th>' + day + '</th>'; });
    html += '</tr>';
    for (let p = 0; p < 6; p++) {
        html += '<tr>' + (customMode ? '' : '<th>第' + (p + 1) + '节</th>');
        for (let d = 0; d < 5; d++) {
            const cell = (cfg.timetable[d] && cfg.timetable[d][p]) || { course: '', classStr: '' };
            html += "<td><div class='timetable-cell' data-day='" + d + "' data-p='" + p + "' draggable='true'>" +
                "<input type='text' class='tt-course' placeholder='' value='" + escapeHtml(cell.course || '') + "' autocomplete='off' spellcheck='false'>" +
                "<input type='text' class='tt-class' placeholder='' value='" + escapeHtml(cell.classStr || '') + "' autocomplete='off' spellcheck='false'>" +
                '</div></td>';
        }
        html += '</tr>';
    }
    html += '</table>';
    container.innerHTML = html;
    updateTimetablePlaceholders();
    bindTimetableEvents();
    if (!customMode) {
        renderExpectedStudents();
    } else {
        const ttContainer = $('#expected-students-container-tt');
        if (ttContainer) ttContainer.innerHTML = '';
    }
}

function updateTimetablePlaceholders() {
    const cells = $$('#timetable-container .timetable-cell');
    let hasAny = false;
    cells.forEach((cell) => {
        const c = cell.querySelector('.tt-course');
        const cls = cell.querySelector('.tt-class');
        if ((c && c.value.trim()) || (cls && cls.value.trim())) hasAny = true;
    });
    let first = true;
    cells.forEach((cell) => {
        const c = cell.querySelector('.tt-course');
        const cls = cell.querySelector('.tt-class');
        if (!c || !cls) return;
        if (!hasAny && first) {
            c.placeholder = '授课课程';
            cls.placeholder = '授课班级';
            first = false;
        } else {
            c.placeholder = '';
            cls.placeholder = '';
        }
    });
}

function bindTimetableEvents() {
    const container = $('#timetable-container');
    if (!container) return;
    const stage = $('#timetable-stage');
    const overlay = $('#timetable-delete-overlay');

    // 全局只绑定一次拖拽遮罩更新
    if (!window.__ttDeleteBound) {
        window.__ttDeleteBound = true;
        document.addEventListener('dragover', (event) => {
            if (!state.draggedCell) return;
            if (!stage || !overlay) return;
            const rect = stage.getBoundingClientRect();
            const withinY = event.clientY >= rect.top - 60 && event.clientY <= rect.bottom + 60;
            const side = state.dragDeleteSide || 'right';
            let ready = false;
            let far = false;
            if (withinY) {
                if (side === 'right') {
                    ready = event.clientX >= rect.right - 10;
                    far = event.clientX > rect.right + 40;
                } else {
                    ready = event.clientX <= rect.left + 10;
                    far = event.clientX < rect.left - 40;
                }
            }
            state.dragDeleteReady = ready;
            if (ready) {
                overlay.className = 'timetable-delete-overlay show side-' + side + (far ? ' armed' : '');
            } else {
                overlay.className = 'timetable-delete-overlay';
            }
        });
    }

    container.querySelectorAll('.timetable-cell').forEach((cell) => {
        cell.querySelectorAll('input').forEach((input) => {
            input.addEventListener('blur', () => {
                updateTimetableFromDom();
                updateTimetablePlaceholders();
            });
            input.addEventListener('keydown', (event) => {
                if (event.key === 'Enter') input.blur();
            });
        });
        cell.addEventListener('dragstart', (event) => {
            state.draggedCell = cell;
            const day = parseInt(cell.dataset.day, 10);
            state.dragDeleteSide = (isNaN(day) || day < 3) ? 'right' : 'left';
            state.dragDeleteReady = false;
            if (overlay) overlay.className = 'timetable-delete-overlay';
            try {
                event.dataTransfer.effectAllowed = 'copyMove';
                event.dataTransfer.setData('text/plain', 'cell');
            } catch (err) { /* ignore */ }
        });
        cell.addEventListener('dragover', (event) => {
            event.preventDefault();
            try { event.dataTransfer.dropEffect = 'copy'; } catch (err) { /* ignore */ }
            cell.classList.add('drag-over');
        });
        cell.addEventListener('dragleave', () => cell.classList.remove('drag-over'));
        cell.addEventListener('drop', (event) => {
            event.preventDefault();
            cell.classList.remove('drag-over');
            const source = state.draggedCell;
            if (source && source !== cell) {
                const sourceCourse = source.querySelector('.tt-course');
                const sourceClass = source.querySelector('.tt-class');
                const targetCourse = cell.querySelector('.tt-course');
                const targetClass = cell.querySelector('.tt-class');
                if (targetCourse && sourceCourse) targetCourse.value = sourceCourse.value;
                if (targetClass && sourceClass) targetClass.value = sourceClass.value;
                updateTimetableFromDom();
            }
        });
        cell.addEventListener('dragend', () => {
            const source = state.draggedCell;
            const shouldDelete = !!state.dragDeleteReady;
            state.draggedCell = null;
            state.dragDeleteReady = false;
            if (overlay) overlay.className = 'timetable-delete-overlay';
            if (shouldDelete && source) {
                const course = source.querySelector('.tt-course');
                const cls = source.querySelector('.tt-class');
                if (course) course.value = '';
                if (cls) cls.value = '';
                updateTimetableFromDom();
            }
        });
    });
}

function updateTimetableFromDom() {
    const cfg = ensureCfgDefaults();
    const timetable = [];
    for (let d = 0; d < 5; d++) {
        timetable.push([]);
        for (let p = 0; p < 6; p++) timetable[d].push({ course: '', classStr: '' });
    }
    $$('#timetable-container .timetable-cell').forEach((cell) => {
        const day = parseInt(cell.dataset.day, 10);
        const period = parseInt(cell.dataset.p, 10);
        const course = cell.querySelector('.tt-course');
        const cls = cell.querySelector('.tt-class');
        timetable[day][period] = {
            course: course ? course.value.trim() : '',
            classStr: cls ? cls.value.trim() : ''
        };
    });
    cfg.timetable = timetable;
    patchConfig({ timetable: timetable });
    renderExpectedStudents();
    renderTimetableExpectedIfVisible();
}

/* ------------------------- 设置页 ------------------------- */

function renderAiPage() {
    const cfg = ensureCfgDefaults();
    const model = $('#setting-model');
    const url = $('#setting-url');
    const key = $('#setting-key');
    if (model && document.activeElement !== model) model.value = cfg.model || '';
    if (url && document.activeElement !== url) url.value = cfg.url || '';
    if (key && document.activeElement !== key) key.value = cfg.key || '';

    const searchUrl = $('#setting-search-url');
    const searchKey = $('#setting-search-key');
    if (searchUrl && document.activeElement !== searchUrl) searchUrl.value = cfg.searchUrl || '';
    if (searchKey && document.activeElement !== searchKey) searchKey.value = cfg.searchKey || '';

    const viewSelect = $('#setting-default-view');
    if (viewSelect) {
        viewSelect.innerHTML = DEFAULT_VIEW_OPTIONS.map((opt) => '<option value="' + opt.id + '">' + escapeHtml(opt.name) + '</option>').join('');
        viewSelect.value = cfg.defaultView || 'view-home';
    }

    const autoConvert = $('#toggle-auto-convert');
    if (autoConvert) autoConvert.checked = !(cfg.app && cfg.app.autoConvertLegacy === false);

    const savePathInput = $('#setting-save-path');
    if (savePathInput && document.activeElement !== savePathInput) savePathInput.value = cfg.savePath || '';

    setSettingsTab(state.settingsTab);
    renderAddinPage();
}

function setSettingsTab(tab) {
    state.settingsTab = tab === 'model' ? 'model' : 'general';
    $$('#settings-tabs .settings-tab').forEach((button) => {
        button.classList.toggle('active', button.dataset.settingsTab === state.settingsTab);
    });
    const general = $('#settings-general');
    const model = $('#settings-model');
    if (general) general.style.display = state.settingsTab === 'general' ? '' : 'none';
    if (model) model.style.display = state.settingsTab === 'model' ? '' : 'none';
}

function renderNamingEditor() {
    const container = $('#naming-container');
    if (!container) return;
    const cfg = ensureCfgDefaults();
    const host = state.namingHost;
    const values = host === 'excel' ? (cfg.excelNamingVals || ['教师授课日志', '', '日期', '']) : (cfg.namingVals || ['课题', '', '日期', '']);
    const seps = host === 'excel' ? (cfg.excelNamingSeps || ['-', '-', '-']) : (cfg.namingSeps || ['-', '-', '-']);
    const options = NAMING_OPTIONS[host];
    let html = '';
    for (let i = 0; i < 4; i++) {
        const value = values[i] || '';
        const display = value ? value : '无';
        const opts = options.map((opt) => {
            const label = opt === '无' ? '无' : opt;
            return "<div class='naming-combo-item' data-value='" + escapeHtml(opt === '无' ? '' : opt) + "'>" + escapeHtml(label) + '</div>';
        }).join('');
        html += "<div class='naming-combo-wrapper" + (i === 3 ? ' last' : '') + "'>" +
            "<div class='naming-combo'>" +
            "<input type='text' id='naming-val-" + i + "' value='" + escapeHtml(display) + "' readonly data-slot='" + i + "' style='cursor:pointer;'>" +
            "<div class='naming-combo-arrow'><svg viewBox='0 0 24 24'><polyline points='6 9 12 15 18 9'></polyline></svg></div>" +
            "<div class='naming-combo-list'>" + opts + '</div>' +
            '</div>';
        if (i < 3) {
            html += "<div class='naming-sep' data-slot='" + i + "'>" + escapeHtml(seps[i] === ' ' ? '空格' : seps[i]) + '</div>';
        }
        html += '</div>';
    }
    container.innerHTML = html;
    bindNamingEvents(host);
    const hint = $('#naming-hint');
    if (hint) {
        hint.textContent = host === 'word'
            ? '示例：课题 - 日期 → 「汽车发动机拆装-2026年12月」.docx'
            : '示例：教师授课日志 - 授课教师 - 日期 → 「教师授课日志-张老师-2026年12月」.xlsx';
    }
}

function bindNamingEvents(host) {
    const container = $('#naming-container');
    if (!container) return;
    container.querySelectorAll('.naming-combo').forEach((combo) => {
        const input = combo.querySelector('input');
        const list = combo.querySelector('.naming-combo-list');
        if (!input || !list) return;
        input.addEventListener('click', (event) => {
            event.stopPropagation();
            $$('.naming-combo-list').forEach((el) => { if (el !== list) el.classList.remove('show'); });
            list.classList.toggle('show');
        });
        list.querySelectorAll('.naming-combo-item').forEach((item) => {
            item.addEventListener('click', (event) => {
                event.stopPropagation();
                const value = item.dataset.value || '';
                input.value = value || '无';
                list.classList.remove('show');
                const slot = parseInt(input.dataset.slot, 10);
                saveNamingSlot(host, slot, value);
            });
        });
    });
    container.querySelectorAll('.naming-sep').forEach((sep) => {
        sep.addEventListener('click', () => {
            const types = ['-', '+', ' ', ','];
            const labels = ['-', '+', '空格', ','];
            const slot = parseInt(sep.dataset.slot, 10);
            const current = sep.textContent === '空格' ? ' ' : sep.textContent;
            let index = types.indexOf(current);
            if (index === -1) index = 0;
            const next = (index + 1) % types.length;
            sep.textContent = labels[next];
            saveNamingSep(host, slot, types[next]);
        });
    });
}

function saveNamingSlot(host, slot, value) {
    const cfg = ensureCfgDefaults();
    const valuesKey = host === 'excel' ? 'excelNamingVals' : 'namingVals';
    const values = (cfg[valuesKey] || ['', '', '', '']).slice();
    values[slot] = value;
    patchConfig({ [valuesKey]: values });
}

function saveNamingSep(host, slot, value) {
    const cfg = ensureCfgDefaults();
    const sepsKey = host === 'excel' ? 'excelNamingSeps' : 'namingSeps';
    const seps = (cfg[sepsKey] || ['-', '-', '-']).slice();
    seps[slot] = value;
    patchConfig({ [sepsKey]: seps });
}

/* ------------------------- 加载项页 ------------------------- */

function formatManifestVersion(version) {
    const parts = String(version || '').split('.');
    if (parts.length >= 4) return parts.slice(0, 3).join('.');
    return String(version || '');
}

function renderAddinPage() {
    const diag = state.diagnostics;
    const health = state.health || {};
    const office = (diag && diag.office) || health.office || {};
    const addin = (diag && diag.addin) || health.addin || {};
    const server = (diag && diag.server) || health.server || {};

    const alertBox = $('#addin-alert');
    const alerts = [];
    if (!server.tls) {
        alerts.push('<div class="err-banner">HTTPS 未启用，Office 加载项可能无法加载</div>');
    } else if (!addin.installed) {
        alerts.push('<div class="warn-banner">加载项未注册，请点击「重新安装」后重启 Office</div>');
    } else if (addin.officeRunning || office.anyRunning) {
        alerts.push('<div class="warn-banner">Office 正在运行，重新安装加载项后需重启 Office</div>');
    }
    if (alertBox) alertBox.innerHTML = alerts.join('');

    const legacyCard = $('#legacy-card');
    const legacyList = $('#legacy-list');
    const catalogs = addin.legacyCatalogs || [];
    if (legacyCard && legacyList) {
        if (catalogs.length === 0) {
            legacyCard.style.display = 'none';
        } else {
            legacyCard.style.display = 'block';
            legacyList.innerHTML = catalogs
                .map((item) => '<div class="key-value"><span class="kv-key">旧共享目录</span>' +
                    '<span class="kv-value" style="font-size:12px;">' + escapeHtml(item.url) + '</span>' +
                    '<button class="btn-danger" data-action="remove-legacy" data-guid="' + escapeHtml(item.guid) + '" style="margin-left:12px;padding:5px 10px;font-size:12px;">移除</button></div>')
                .join('');
        }
    }

    const cfg = state.cfg || {};
    const autoStart = $('#toggle-autostart');
    const closeConfirm = $('#toggle-close-confirm');
    if (autoStart) autoStart.checked = !!(state.appInfo && state.appInfo.autostart) || !!(cfg.app && cfg.app.autoStart);
    if (closeConfirm) closeConfirm.checked = !(cfg.app && cfg.app.closeConfirm === false);
}

/* ------------------------- 关于页 ------------------------- */

function renderAboutPage() {
    const info = state.appInfo || {};
    const paths = (state.diagnostics && state.diagnostics.paths) || {};
    const versionEl = $('#about-version');
    if (versionEl) versionEl.textContent = 'v' + (info.version || (state.health && state.health.app && state.health.app.version) || '—');
    const setText = (id, value) => {
        const el = $('#' + id);
        if (el) el.textContent = value || '—';
    };
    setText('about-data-dir', paths.dataDir || info.dataDir);
    setText('about-log-dir', paths.logDir || info.logDir);
    setText('about-exe', info.exe);
}

/* ------------------------- 模板页 ------------------------- */

function templateCardHtml(tpl, opts) {
    opts = opts || {};
    const appCls = tpl.app === 'excel' ? 'excel' : 'word';
    const letter = appCls === 'excel' ? 'E' : 'W';
    const attrs = ' data-kind="' + tpl.kind + '"' + (tpl.kind === 'default' ? ' data-key="' + escapeHtml(tpl.key || '') + '"' : ' data-id="' + escapeHtml(tpl.id || '') + '"');
    const edit = opts.showEdit
        ? '<button type="button" class="tpl-edit-btn" data-action="edit-template-file" data-kind="' + tpl.kind + '"' +
          (tpl.kind === 'default' ? ' data-key="' + escapeHtml(tpl.key || '') + '"' : ' data-id="' + escapeHtml(tpl.id || '') + '"') +
          ' title="修改模板文件路径">' + PROF_EDIT_SVG + '</button>'
        : '';
    const thumb = tpl.thumb
        ? '<img src="' + escapeHtml(tpl.thumb) + '" alt="" onerror="this.parentElement.classList.add(\'no-thumb\');this.remove();" />'
        : '';
    return '<div class="tpl-card" data-app="' + appCls + '"' + attrs + '>' +
        edit +
        '<div class="tpl-thumb' + (tpl.thumb ? '' : ' no-thumb') + '">' +
        thumb +
        '<div class="tpl-no-thumb"><span>无缩略图</span></div>' +
        '</div>' +
        '<div class="tpl-name"><span class="tpl-app-tag ' + appCls + '">' + letter + '</span><span class="tpl-name-text">' + escapeHtml(tpl.name) + '</span></div>' +
        '</div>';
}

function availableTemplates() {
    const cfg = ensureCfgDefaults();
    const list = [];
    const overrides = (cfg.app && cfg.app.defaultTemplateOverrides) || {};
    if (isTeacherProfession()) {
        DEFAULT_TEMPLATES.forEach((t) => {
            const ov = overrides[t.key];
            const hasFileOverride = !!(ov && ov.file);
            const app = hasFileOverride ? (ov.app === 'excel' ? 'excel' : 'word') : t.app;
            const thumb = hasFileOverride
                ? '/api/templates/thumb?default=' + encodeURIComponent(t.key) + '&t=' + Date.now()
                : t.thumb;
            list.push({ kind: 'default', key: t.key, name: t.name, app: app, thumb: thumb });
        });
    }
    (cfg.templates || []).forEach((t) => {
        const app = t.app === 'excel' ? 'excel' : 'word';
        list.push({
            kind: 'custom',
            id: t.id,
            name: t.name || '自定义模板',
            app: app,
            thumb: '/api/templates/thumb?id=' + encodeURIComponent(t.id) + '&t=' + Date.now()
        });
    });
    return list;
}

function templateKeyOf(tpl) {
    return tpl.kind === 'default' ? 'default:' + tpl.key : 'custom:' + tpl.id;
}

function overviewTemplateSelection() {
    const available = availableTemplates();
    const cfg = ensureCfgDefaults();
    const recentKeys = Array.isArray(cfg.app.recentTemplates) ? cfg.app.recentTemplates : [];
    const byKey = {};
    available.forEach((tpl) => { byKey[templateKeyOf(tpl)] = tpl; });
    const recent = [];
    recentKeys.forEach((key) => {
        const tpl = byKey[key];
        if (tpl && recent.indexOf(tpl) === -1) recent.push(tpl);
    });
    return { items: recent.length ? recent : available, isRecent: recent.length > 0, available: available };
}

function renderTemplatesPage() {
    const grid = $('#template-grid');
    if (!grid) return;
    const items = availableTemplates();
    if (items.length === 0) {
        grid.innerHTML = '<p class="empty-hint tpl-empty">暂无模板，点击右上角「新建模板」导入 Word / Excel 文档。</p>';
        return;
    }
    grid.innerHTML = items.map((tpl) => templateCardHtml(tpl, { showEdit: true })).join('');
}

function renderOverviewTemplates() {
    const grid = $('#overview-templates');
    if (!grid) return;
    const titleEl = $('#overview-templates-title');
    const empty = $('#overview-template-empty');
    const selection = overviewTemplateSelection();
    if (titleEl) titleEl.textContent = selection.isRecent ? '最近打开的模板' : '可用模板';
    if (selection.items.length === 0) {
        grid.innerHTML = '';
        if (empty) {
            empty.style.display = '';
            empty.innerHTML = '<span>当前职业还没有可用模板，请先新建模板。</span>' +
                '<button type="button" class="btn-primary" data-action="new-template">新建模板</button>' +
                '<button type="button" class="btn-secondary" data-action="goto-templates">前往模板页</button>';
        }
        return;
    }
    if (empty) { empty.style.display = 'none'; empty.innerHTML = ''; }
    grid.innerHTML = selection.items.map((tpl) => templateCardHtml(tpl, { showEdit: false })).join('');
}

function openTemplateModal() {
    state.newTemplatePath = '';
    const modal = $('#template-modal');
    const input = $('#template-source-path');
    const nameInput = $('#template-name-input');
    const create = $('#template-create-btn');
    if (input) input.value = '';
    if (nameInput) nameInput.value = '';
    if (create) create.disabled = true;
    if (modal) {
        modal.classList.add('open');
        const content = modal.querySelector('.modal-content');
        if (content) content.classList.add('open');
    }
}

function closeTemplateModal() {
    const modal = $('#template-modal');
    if (modal) {
        modal.classList.remove('open');
        const content = modal.querySelector('.modal-content');
        if (content) content.classList.remove('open');
    }
}

async function pickTemplateFile() {
    const btn = $('#template-pick-file');
    if (btn) btn.disabled = true;
    try {
        const res = await api('/api/dialog/file', 'POST', {});
        if (res && res.path) {
            state.newTemplatePath = res.path;
            const input = $('#template-source-path');
            if (input) input.value = res.path;
            const create = $('#template-create-btn');
            if (create) create.disabled = false;
        }
    } catch (err) {
        toast('选择文件失败：' + err.message);
    } finally {
        if (btn) btn.disabled = false;
    }
}

async function createTemplateFromModal() {
    if (!state.newTemplatePath) return;
    const btn = $('#template-create-btn');
    if (btn) btn.disabled = true;
    try {
        const nameInput = $('#template-name-input');
        const name = nameInput ? nameInput.value.trim() : '';
        await api('/api/templates/create', 'POST', { path: state.newTemplatePath, name: name });
        closeTemplateModal();
        await loadConfig();
        syncSidebarForProfession();
        if (state.page === 'templates') renderTemplatesPage();
    } catch (err) {
        toast('创建模板失败：' + err.message);
        if (btn) btn.disabled = false;
    }
}

async function openTemplateFileModal(kind, key, id) {
    state.editingTemplateFile = {
        kind: kind === 'default' ? 'default' : 'custom',
        key: key || '',
        id: id || '',
        name: '',
        originalPath: '',
        originalSavePath: '',
        defaultSavePath: ''
    };
    const modal = $('#template-file-modal');
    const input = $('#template-file-path');
    const saveInput = $('#template-save-path');
    const hint = $('#template-file-hint');
    const defaultHint = $('#template-default-save-hint');
    const save = $('#template-file-save');
    if (input) input.value = '';
    if (saveInput) saveInput.value = '';
    if (save) save.disabled = true;
    if (hint) hint.textContent = '正在读取模板信息…';
    if (defaultHint) defaultHint.textContent = '';
    if (modal) {
        modal.classList.add('open');
        const content = modal.querySelector('.modal-content');
        if (content) content.classList.add('open');
    }
    try {
        const query = state.editingTemplateFile.kind === 'default'
            ? ('kind=default&key=' + encodeURIComponent(state.editingTemplateFile.key))
            : ('kind=custom&id=' + encodeURIComponent(state.editingTemplateFile.id));
        const info = await api('/api/templates/file-info?' + query);
        state.editingTemplateFile.name = info.name || '';
        state.editingTemplateFile.originalPath = info.path || '';
        state.editingTemplateFile.originalSavePath = info.savePath || '';
        state.editingTemplateFile.defaultSavePath = info.defaultSavePath || '';
        if (input) input.value = info.path || '';
        if (saveInput) saveInput.value = info.savePath || '';
        if (hint) hint.textContent = '模板：' + (info.name || '') + '。可修改模板文件与生成文件的保存位置；保存位置留空时使用默认保存位置。';
        if (defaultHint) defaultHint.textContent = '默认保存位置：' + (info.defaultSavePath || '文档\SchemaAI 输出') + '（可在「设置 → 通用 → 保存位置」修改）';
        if (saveInput) saveInput.placeholder = '留空使用默认保存位置';
    } catch (err) {
        if (hint) hint.textContent = '请选择或输入新的文件路径来替换当前模板文件。';
    }
    updateTemplateFileSaveState();
}

function closeTemplateFileModal() {
    const modal = $('#template-file-modal');
    if (modal) {
        modal.classList.remove('open');
        const content = modal.querySelector('.modal-content');
        if (content) content.classList.remove('open');
    }
    state.editingTemplateFile = null;
}

function updateTemplateFileSaveState() {
    const input = $('#template-file-path');
    const saveInput = $('#template-save-path');
    const save = $('#template-file-save');
    if (!input || !save) return;
    const info = state.editingTemplateFile || {};
    const filePath = input.value.trim();
    const savePath = (saveInput ? saveInput.value : '').trim();
    const fileChanged = filePath !== (info.originalPath || '');
    const saveChanged = savePath !== (info.originalSavePath || '');
    save.disabled = !filePath || (!fileChanged && !saveChanged);
}

async function pickTemplateReplacementFile() {
    const btn = $('#template-file-pick');
    if (btn) btn.disabled = true;
    try {
        const res = await api('/api/dialog/file', 'POST', {});
        if (res && res.path) {
            const input = $('#template-file-path');
            if (input) {
                input.value = res.path;
                updateTemplateFileSaveState();
            }
        }
    } catch (err) {
        toast('选择文件失败：' + err.message);
    } finally {
        if (btn) btn.disabled = false;
    }
}

async function pickTemplateSaveFolder() {
    const btn = $('#template-save-pick');
    if (btn) btn.disabled = true;
    try {
        const info = state.editingTemplateFile || {};
        const saveInput = $('#template-save-path');
        const current = saveInput ? saveInput.value.trim() : '';
        const res = await api('/api/dialog/folder', 'POST', { defaultPath: current || info.defaultSavePath || '' });
        if (res && res.path) {
            if (saveInput) saveInput.value = res.path;
            updateTemplateFileSaveState();
        }
    } catch (err) {
        toast('选择文件夹失败：' + err.message);
    } finally {
        if (btn) btn.disabled = false;
    }
}

async function saveTemplateFileChange() {
    const info = state.editingTemplateFile;
    if (!info) return;
    const input = $('#template-file-path');
    const saveInput = $('#template-save-path');
    const path = input ? input.value.trim() : '';
    const savePath = saveInput ? saveInput.value.trim() : '';
    if (!path) {
        toast('请选择或输入模板文件路径');
        return;
    }
    const save = $('#template-file-save');
    if (save) save.disabled = true;
    try {
        await api('/api/templates/update-file', 'POST', {
            kind: info.kind,
            key: info.key,
            id: info.id,
            path: path,
            savePath: savePath
        });
        closeTemplateFileModal();
        await loadConfig();
        syncSidebarForProfession();
        if (state.page === 'templates') renderTemplatesPage();
        else if (state.page === 'overview') renderOverview();
        toast('模板已更新');
    } catch (err) {
        toast('更新模板失败：' + err.message);
        updateTemplateFileSaveState();
    }
}

async function openDefaultTemplate(key) {
    if (state.openingTemplate) return;
    state.openingTemplate = true;
    try {
        await api('/api/templates/open-default', 'POST', { key: key });
    } catch (err) {
        toast('打开模板失败：' + err.message);
    } finally {
        state.openingTemplate = false;
    }
}

async function editCustomTemplate(id) {
    if (state.openingTemplate) return;
    state.openingTemplate = true;
    try {
        await api('/api/templates/open', 'POST', { id: id });
    } catch (err) {
        toast('打开模板失败：' + err.message);
    } finally {
        state.openingTemplate = false;
    }
}

/* ------------------------- 自定义职业编辑辅助 ------------------------- */

function collectCustomFields(container) {
    const rows = [];
    if (!container) return rows;
    container.querySelectorAll('[data-field-row]').forEach((row, index) => {
        const labelEl = row.querySelector('.cf-label');
        const valueEl = row.querySelector('.cf-value');
        const label = labelEl ? labelEl.value.trim() : '';
        const value = valueEl ? valueEl.value : '';
        if (label || value) {
            rows.push({ id: 'field_' + (index + 1) + '_' + Date.now().toString(36), label: label, value: value });
        }
    });
    return rows;
}

function collectCustomModules() {
    const modules = [];
    $$('#custom-modules .custom-module').forEach((moduleEl, index) => {
        const nameEl = moduleEl.querySelector('.module-name');
        const name = nameEl ? nameEl.value.trim() : '';
        const fields = collectCustomFields(moduleEl.querySelector('.module-fields'));
        if (name || fields.length) {
            modules.push({ id: 'module_' + (index + 1) + '_' + Date.now().toString(36), name: name, fields: fields });
        }
    });
    return modules;
}

/* ------------------------- 事件绑定 ------------------------- */

function bindStaticEvents() {
    $$('.nav-item').forEach((item) => {
        item.addEventListener('click', () => switchPage(item.dataset.page));
    });

    document.addEventListener('click', (event) => {
        $$('.naming-combo-list').forEach((list) => {
            if (!list.parentElement.contains(event.target)) list.classList.remove('show');
        });
    });

    // 最近路径下拉
    document.addEventListener('click', (event) => {
        const toggle = event.target.closest('.path-history-btn');
        if (toggle) {
            const menu = $('#' + toggle.dataset.menu);
            $$('.path-history-menu').forEach((item) => { if (item !== menu) item.classList.remove('show'); });
            if (menu) menu.classList.toggle('show');
            return;
        }
        const item = event.target.closest('.path-history-item');
        if (item) {
            const menu = item.closest('.path-history-menu');
            const input = menu && menu.id === 'word-path-menu' ? $('#word-path-input') : $('#excel-path-input');
            if (input) {
                input.value = item.dataset.path || '';
                input.dispatchEvent(new Event('input', { bubbles: true }));
            }
            if (menu) menu.classList.remove('show');
            return;
        }
        if (!event.target.closest('.path-input-wrap')) {
            $$('.path-history-menu').forEach((menu) => menu.classList.remove('show'));
        }
    });

    // 模板卡片点击：默认模板打开文档，自定义模板进入编辑
    document.addEventListener('click', async (event) => {
        if (event.target.closest('[data-action]')) return;
        const card = event.target.closest('.tpl-card');
        if (!card) return;
        if (card.dataset.kind === 'custom') {
            await editCustomTemplate(card.dataset.id || '');
        } else if (card.dataset.kind === 'default') {
            await openDefaultTemplate(card.dataset.key || '');
        }
    });

    // 用户设置
    const teacher = $('#setting-teacher');
    if (teacher) teacher.addEventListener('input', () => patchConfig({ teacher: teacher.value }));
    const major = $('#setting-major');
    if (major) major.addEventListener('input', () => patchConfig({ major: major.value }));

    bindAddLibrary('#new-course-input', '#add-course-btn', 'course');
    bindAddLibrary('#new-class-input', '#add-class-btn', 'class');

    // 概览页文件路径输入：切换页面后仍保存，并自动忽略复制带来的引号
    [['#word-path-input', 'lastWordPath'], ['#excel-path-input', 'lastExcelPath']].forEach(([selector, key]) => {
        const input = $(selector);
        if (!input) return;
        const persist = () => {
            // 保留用户输入的原始路径，不在输入框里改写（打开文件时才做引号清理）
            const value = input.value;
            const cfg = state.cfg || {};
            if (!cfg.app) cfg.app = {};
            if (cfg.app[key] !== value) {
                cfg.app[key] = value;
                patchConfig({ app: { [key]: value } });
            }
        };
        input.addEventListener('input', persist);
        input.addEventListener('blur', persist);
        input.addEventListener('keydown', (event) => {
            if (event.key === 'Enter') persist();
        });
    });

    document.addEventListener('click', (event) => {
        const chipBtn = event.target.closest('.chip button');
        if (chipBtn) {
            removeLibraryItem(chipBtn.dataset.kind, chipBtn.dataset.value);
            return;
        }
        const expectedInput = event.target.closest('.expected-item input');
        if (expectedInput) expectedInput.dataset.editing = '1';
    });

    document.addEventListener('change', (event) => {
        const input = event.target.closest('.expected-item input');
        if (!input) return;
        const cfg = ensureCfgDefaults();
        const cls = input.dataset.class;
        const value = input.value.trim();
        cfg.expectedStudents[cls] = value === '' ? '' : String(parseInt(value, 10) || 0);
        patchConfig({ expectedStudents: cfg.expectedStudents });
    });

    // 课程表清空
    const clearTt = $('#clear-timetable-btn');
    if (clearTt) {
        clearTt.addEventListener('click', () => {
            if (!confirm('确定要清空课程表吗？')) return;
            const cfg = ensureCfgDefaults();
            cfg.timetable = [];
            for (let d = 0; d < 5; d++) {
                const day = [];
                for (let p = 0; p < 6; p++) day.push({ course: '', classStr: '' });
                cfg.timetable.push(day);
            }
            patchConfig({ timetable: cfg.timetable });
            renderTimetable();
            toast('课程表已清空');
        });
    }

    // AI 设置
    const model = $('#setting-model');
    if (model) model.addEventListener('input', () => patchConfig({ model: model.value }));
    const url = $('#setting-url');
    if (url) {
        url.addEventListener('input', () => patchConfig({ url: url.value }));
        url.addEventListener('blur', () => {
            let value = (url.value || '').trim();
            if (value && !/^https?:\/\//i.test(value)) value = 'https://' + value;
            url.value = value;
            patchConfig({ url: value });
        });
    }
    const key = $('#setting-key');
    if (key) key.addEventListener('input', () => patchConfig({ key: key.value }));
    const toggleKey = $('#toggle-key');
    if (toggleKey) {
        toggleKey.addEventListener('click', () => {
            if (!key) return;
            const show = key.type === 'password';
            key.type = show ? 'text' : 'password';
            toggleKey.textContent = show ? '隐藏' : '显示';
        });
    }
    const viewSelect = $('#setting-default-view');
    if (viewSelect) viewSelect.addEventListener('change', () => patchConfig({ defaultView: viewSelect.value }));

    // 搜索接口（用于加载项自动配图；留空使用内置 Bing 图片搜索）
    const searchUrlInput = $('#setting-search-url');
    if (searchUrlInput) {
        searchUrlInput.addEventListener('input', () => patchConfig({ searchUrl: searchUrlInput.value }));
        searchUrlInput.addEventListener('blur', () => {
            let value = (searchUrlInput.value || '').trim();
            if (value && !/^https?:\/\//i.test(value)) value = 'https://' + value;
            searchUrlInput.value = value;
            patchConfig({ searchUrl: value });
        });
    }
    const searchKeyInput = $('#setting-search-key');
    if (searchKeyInput) {
        searchKeyInput.addEventListener('input', () => patchConfig({ searchKey: searchKeyInput.value }));
    }
    const toggleSearchKey = $('#toggle-search-key');
    if (toggleSearchKey && searchKeyInput) {
        toggleSearchKey.addEventListener('click', () => {
            const show = searchKeyInput.type === 'password';
            searchKeyInput.type = show ? 'text' : 'password';
            toggleSearchKey.textContent = show ? '隐藏' : '显示';
        });
    }

    // AI 连通测试
    const testAiBtn = $('#test-ai-btn');
    if (testAiBtn) {
        testAiBtn.addEventListener('click', async () => {
            const resultEl = $('#ai-test-result');
            const modelInput = $('#setting-model');
            const urlInput = $('#setting-url');
            const keyInput = $('#setting-key');
            const payload = {
                model: modelInput ? modelInput.value.trim() : '',
                url: urlInput ? urlInput.value.trim() : '',
                key: keyInput ? keyInput.value : ''
            };
            testAiBtn.disabled = true;
            if (resultEl) {
                resultEl.className = 'test-result pending';
                resultEl.textContent = '测试中…';
            }
            try {
                const res = await api('/api/ai/test', 'POST', payload);
                if (resultEl) {
                    if (res.ok) {
                        resultEl.className = 'test-result ok';
                        resultEl.textContent = '连接成功 · ' + (res.latencyMs || 0) + 'ms' + (res.reply ? ' · 回复：' + res.reply : '');
                        resultEl.title = res.detail || '';
                    } else {
                        resultEl.className = 'test-result err';
                        resultEl.textContent = res.error || '连接失败';
                    }
                }
            } catch (err) {
                if (resultEl) {
                    resultEl.className = 'test-result err';
                    resultEl.textContent = '连接失败：' + err.message;
                }
            } finally {
                testAiBtn.disabled = false;
            }
        });
    }

    const savePath = $('#setting-save-path');
    if (savePath) savePath.addEventListener('input', () => patchConfig({ savePath: savePath.value }));
    const browse = $('#browse-path-btn');
    if (browse) {
        browse.addEventListener('click', async () => {
            browse.disabled = true;
            try {
                const res = await api('/api/dialog/folder', 'POST', { defaultPath: (state.cfg && state.cfg.savePath) || '' });
                if (res.path) {
                    if (savePath) savePath.value = res.path;
                    patchConfig({ savePath: res.path });
                    toast('已选择保存位置');
                }
            } catch (err) {
                toast('选择目录失败：' + err.message);
            } finally {
                browse.disabled = false;
            }
        });
    }
    const openSave = $('#open-save-path-btn');
    if (openSave) {
        openSave.addEventListener('click', async () => {
            try {
                await api('/api/open-path', 'POST', { path: (state.cfg && state.cfg.savePath) || '' });
            } catch (err) {
                toast('打开目录失败：' + err.message);
            }
        });
    }

    // 命名规则标签页
    const tabs = $('#naming-tabs');
    if (tabs) {
        tabs.querySelectorAll('button').forEach((button) => {
            button.addEventListener('click', () => {
                state.namingHost = button.dataset.host;
                tabs.querySelectorAll('button').forEach((b) => b.classList.toggle('active', b === button));
                renderNamingEditor();
            });
        });
    }

    // 加载项页开关
    const autoStart = $('#toggle-autostart');
    if (autoStart) {
        autoStart.addEventListener('change', async () => {
            try {
                await api('/api/app/autostart', 'POST', { enabled: autoStart.checked });
                if (!state.appInfo) state.appInfo = {};
                state.appInfo.autostart = autoStart.checked;
                toast(autoStart.checked ? '已开启开机自启' : '已关闭开机自启');
            } catch (err) {
                autoStart.checked = !autoStart.checked;
                toast('设置失败：' + err.message);
            }
        });
    }
    const closeConfirm = $('#toggle-close-confirm');
    if (closeConfirm) {
        closeConfirm.addEventListener('change', () => {
            patchConfig({ app: { closeConfirm: closeConfirm.checked } });
            toast(closeConfirm.checked ? '关闭窗口前将确认' : '关闭窗口将直接退出');
        });
    }
    const autoConvertToggle = $('#toggle-auto-convert');
    if (autoConvertToggle) {
        autoConvertToggle.addEventListener('change', () => {
            patchConfig({ app: { autoConvertLegacy: autoConvertToggle.checked } });
            toast(autoConvertToggle.checked ? '已开启旧格式自动转换' : '已关闭旧格式自动转换');
        });
    }

    // 设置页标签（通用 / 模型）
    $$('#settings-tabs .settings-tab').forEach((button) => {
        button.addEventListener('click', () => setSettingsTab(button.dataset.settingsTab));
    });

    // 新建模板弹窗
    const pickTemplateBtn = $('#template-pick-file');
    if (pickTemplateBtn) pickTemplateBtn.addEventListener('click', pickTemplateFile);
    const cancelTemplateBtn = $('#template-cancel-btn');
    if (cancelTemplateBtn) cancelTemplateBtn.addEventListener('click', closeTemplateModal);
    const createTemplateBtn = $('#template-create-btn');
    if (createTemplateBtn) createTemplateBtn.addEventListener('click', createTemplateFromModal);
    const templateModal = $('#template-modal');
    if (templateModal) {
        templateModal.addEventListener('click', (event) => {
            if (event.target === templateModal) closeTemplateModal();
        });
    }

    // 修改模板文件弹窗
    const filePickBtn = $('#template-file-pick');
    if (filePickBtn) filePickBtn.addEventListener('click', pickTemplateReplacementFile);
    const fileCancelBtn = $('#template-file-cancel');
    if (fileCancelBtn) fileCancelBtn.addEventListener('click', closeTemplateFileModal);
    const fileSaveBtn = $('#template-file-save');
    if (fileSaveBtn) fileSaveBtn.addEventListener('click', saveTemplateFileChange);
    const filePathInput = $('#template-file-path');
    if (filePathInput) {
        filePathInput.addEventListener('input', updateTemplateFileSaveState);
        filePathInput.addEventListener('keydown', (event) => {
            if (event.key === 'Enter' && !fileSaveBtn.disabled) saveTemplateFileChange();
        });
    }
    const savePathPickBtn = $('#template-save-pick');
    if (savePathPickBtn) savePathPickBtn.addEventListener('click', pickTemplateSaveFolder);
    const templateSavePathInput = $('#template-save-path');
    if (templateSavePathInput) {
        templateSavePathInput.addEventListener('input', updateTemplateFileSaveState);
        templateSavePathInput.addEventListener('keydown', (event) => {
            if (event.key === 'Enter' && !fileSaveBtn.disabled) saveTemplateFileChange();
        });
    }
    const fileModal = $('#template-file-modal');
    if (fileModal) {
        fileModal.addEventListener('click', (event) => {
            if (event.target === fileModal) closeTemplateFileModal();
        });
    }

    // 自定义职业：开启时间表时显示名称输入框
    document.addEventListener('change', (event) => {
        if (event.target && event.target.id === 'custom-enable-timetable') {
            const wrap = $('#custom-timetable-name-wrap');
            if (wrap) wrap.style.display = event.target.checked ? '' : 'none';
        }
    });

    // 通用按钮动作
    document.addEventListener('click', async (event) => {
        const actionEl = event.target.closest('[data-action]');
        if (!actionEl) return;
        const action = actionEl.dataset.action;
        if (actionEl.disabled) return;
        try {
            await handleAction(action, actionEl);
        } catch (err) {
            toast('操作失败：' + err.message);
        }
    });
}

function bindAddLibrary(inputSelector, buttonSelector, kind) {
    const input = $(inputSelector);
    const button = $(buttonSelector);
    if (!input) return;
    const submit = () => {
        addLibraryItem(kind, input.value);
        input.value = '';
        input.focus();
    };
    if (button) button.addEventListener('click', submit);
    input.addEventListener('keydown', (event) => {
        if (event.key === 'Enter') submit();
    });
}

async function handleAction(action, element) {
    switch (action) {
        case 'select-profession': {
            const cfg = ensureCfgDefaults();
            const id = element.dataset.id || '';
            if (!cfg.profession.items.some((item) => item.id === id)) return;
            cfg.profession.activeId = id;
            state.editingProfession = null;
            patchConfig({ profession: cfg.profession });
            renderProfile();
            syncSidebarForProfession();
            if (state.page === 'timetable' && !timetableAvailable()) switchPage('overview');
            return;
        }
        case 'edit-profession': {
            const cfg = ensureCfgDefaults();
            const id = element.dataset.id || '';
            if (!cfg.profession.items.some((item) => item.id === id)) return;
            cfg.profession.activeId = id;
            state.editingProfession = id;
            patchConfig({ profession: cfg.profession });
            renderProfile();
            syncSidebarForProfession();
            const customWrap = $('#custom-profile');
            if (customWrap && customWrap.style.display !== 'none' && customWrap.scrollIntoView) {
                customWrap.scrollIntoView({ behavior: 'smooth', block: 'start' });
            }
            return;
        }
        case 'delete-profession': {
            const cfg = ensureCfgDefaults();
            const id = element.dataset.id || '';
            const item = cfg.profession.items.find((entry) => entry.id === id);
            if (!item || item.type === 'teacher') return;
            if (!confirm('确定删除职业「' + (item.name || '自定义职业') + '」吗？该职业下的输入框和模块也会一并删除。')) return;
            cfg.profession.items = cfg.profession.items.filter((entry) => entry.id !== id);
            if (cfg.profession.activeId === id) cfg.profession.activeId = 'teacher';
            if (state.editingProfession === id) state.editingProfession = null;
            patchConfig({ profession: cfg.profession });
            renderProfile();
            syncSidebarForProfession();
            if (state.page === 'timetable' && !timetableAvailable()) switchPage('overview');
            return;
        }
        case 'add-profession': {
            const cfg = ensureCfgDefaults();
            const id = 'prof_' + Date.now().toString(36);
            cfg.profession.items.push({
                id: id, name: '自定义职业', type: 'custom', personName: '',
                fields: [], modules: [], enableTimetable: false, timetableName: '时间表'
            });
            cfg.profession.activeId = id;
            state.editingProfession = id;
            patchConfig({ profession: cfg.profession });
            renderProfile();
            syncSidebarForProfession();
            const customWrap = $('#custom-profile');
            if (customWrap && customWrap.scrollIntoView) customWrap.scrollIntoView({ behavior: 'smooth', block: 'start' });
            return;
        }
        case 'save-profession': {
            const cfg = ensureCfgDefaults();
            const editingId = state.editingProfession;
            if (!editingId) { renderProfile(); return; }
            const item = cfg.profession.items.find((entry) => entry.id === editingId);
            if (!item) { state.editingProfession = null; renderProfile(); return; }
            if (item.type === 'teacher') {
                state.editingProfession = null;
                renderProfile();
                toast('已保存');
                return;
            }
            const nameEl = $('#custom-profession-name');
            const personEl = $('#custom-person-name');
            item.name = (nameEl && nameEl.value.trim()) || '自定义职业';
            item.personName = (personEl && personEl.value.trim()) || '';
            item.fields = collectCustomFields($('#custom-fields'));
            item.modules = collectCustomModules();
            const ttToggle = $('#custom-enable-timetable');
            item.enableTimetable = !!(ttToggle && ttToggle.checked);
            const ttNameEl = $('#custom-timetable-name');
            item.timetableName = (ttNameEl && ttNameEl.value.trim()) || '时间表';
            state.editingProfession = null;
            patchConfig({ profession: cfg.profession });
            renderProfile();
            syncSidebarForProfession();
            if (state.page === 'timetable' && !timetableAvailable()) switchPage('overview');
            toast('已保存');
            return;
        }
        case 'cancel-profession': {
            state.editingProfession = null;
            renderProfile();
            return;
        }
        case 'add-custom-field': {
            const container = $('#custom-fields');
            if (container) container.insertAdjacentHTML('beforeend', customFieldRowHtml(null));
            return;
        }
        case 'add-module-field': {
            const moduleEl = element.closest('.custom-module');
            const container = moduleEl ? moduleEl.querySelector('.module-fields') : null;
            if (container) container.insertAdjacentHTML('beforeend', customFieldRowHtml(null));
            return;
        }
        case 'add-module': {
            const container = $('#custom-modules');
            if (container) container.insertAdjacentHTML('beforeend', customModuleHtml({ name: '', fields: [] }));
            return;
        }
        case 'remove-custom-row': {
            const row = element.closest('[data-field-row]');
            if (row) row.remove();
            return;
        }
        case 'remove-module': {
            const moduleEl = element.closest('.custom-module');
            if (moduleEl) moduleEl.remove();
            return;
        }
        case 'new-template': openTemplateModal(); return;
        case 'edit-template': await editCustomTemplate(element.dataset.id || ''); return;
        case 'edit-template-file': await openTemplateFileModal(element.dataset.kind || 'custom', element.dataset.key || '', element.dataset.id || ''); return;
        case 'goto-profile': switchPage('profile'); return;
        case 'goto-templates': switchPage('templates'); return;
        case 'goto-timetable': switchPage('timetable'); return;
        case 'goto-ai': switchPage('ai'); return;
        case 'open-save-dir': {
            await api('/api/open-path', 'POST', { path: (state.cfg && state.cfg.savePath) || '' });
            return;
        }
        case 'open-data-dir': {
            const dir = (state.diagnostics && state.diagnostics.paths && state.diagnostics.paths.dataDir) || (state.appInfo && state.appInfo.dataDir);
            await api('/api/open-path', 'POST', { path: dir });
            return;
        }
        case 'open-log-dir': {
            const dir = (state.diagnostics && state.diagnostics.paths && state.diagnostics.paths.logDir) || (state.appInfo && state.appInfo.logDir);
            await api('/api/open-path', 'POST', { path: dir });
            return;
        }
        case 'open-documents-dir': {
            const dir = (state.appInfo && state.appInfo.documentsDir) || '';
            await api('/api/open-path', 'POST', { path: dir });
            return;
        }
        case 'open-word-doc': {
            const input = $('#word-path-input');
            const path = sanitizePathInput(input ? input.value : '');
            await api('/api/office/open', 'POST', { app: 'word', path: path });
            patchConfig({ app: { lastWordPath: path } });
            loadRecentFiles().then(() => { if (state.page === 'overview') renderRecentFiles(); }).catch(() => {});
            return;
        }
        case 'open-excel-doc': {
            const input = $('#excel-path-input');
            const path = sanitizePathInput(input ? input.value : '');
            await api('/api/office/open', 'POST', { app: 'excel', path: path });
            patchConfig({ app: { lastExcelPath: path } });
            loadRecentFiles().then(() => { if (state.page === 'overview') renderRecentFiles(); }).catch(() => {});
            return;
        }
        case 'install-addin': {
            const original = element.textContent;
            element.disabled = true;
            element.textContent = '安装中…';
            try {
                const res = await api('/api/addin/install', 'POST', {});
                toast(res.officeRunning ? '加载项已更新，请重启 Office' : '加载项已安装');
            } finally {
                element.disabled = false;
                element.textContent = original;
            }
            await refreshHealthAndDiagnostics();
            return;
        }
        case 'uninstall-addin': {
            if (!confirm('确定要卸载 Office 加载项吗？（可随时重新安装）')) return;
            await api('/api/addin/uninstall', 'POST', {});
            toast('加载项已卸载，重启 Office 后生效');
            await refreshHealthAndDiagnostics();
            return;
        }
        case 'clear-office-cache': {
            const res = await api('/api/addin/clear-cache', 'POST', {});
            toast('已清理 ' + (res.cleared || []).length + ' 项 Office 缓存');
            await refreshHealthAndDiagnostics();
            return;
        }
        case 'remove-legacy': {
            const guid = element.dataset.guid;
            await api('/api/addin/legacy/remove', 'POST', { guid: guid });
            toast('已移除旧注册');
            await refreshHealthAndDiagnostics();
            return;
        }
        case 'open-github':
            await api('/api/open-url', 'POST', { url: 'https://github.com/Nonexistent-fish/SchemaAI' });
            return;
        case 'create-shortcut': {
            const res = await api('/api/app/shortcut', 'POST', {});
            toast('已创建快捷方式（' + (res.paths || []).length + ' 个）');
            return;
        }
        case 'remove-integration': {
            if (!confirm('将移除 Office 加载项注册、开机自启与快捷方式。确定继续吗？')) return;
            await api('/api/app/remove-integration', 'POST', {});
            toast('已移除 Office 集成');
            await refreshHealthAndDiagnostics();
            return;
        }
        case 'quit-app': {
            if (!confirm('确定要退出 SchemaAI 吗？')) return;
            await api('/api/app/quit', 'POST', {});
            return;
        }
        default:
            return;
    }
}

function refreshSoon() {
    setTimeout(() => { refreshHealthAndDiagnostics(); }, 1200);
}

async function refreshHealthAndDiagnostics() {
    await Promise.all([loadHealth(), loadAddinDiagnostics()]);
    renderStatusLight();
    if (state.page === 'addin') renderAddinPage();
}

/* ------------------------- SSE 实时同步 ------------------------- */

function connectEvents() {
    if (state.sse) {
        try { state.sse.close(); } catch (err) { /* ignore */ }
    }
    const source = new EventSource('/api/events');
    state.sse = source;
    source.onmessage = async (event) => {
        let payload = null;
        try {
            payload = JSON.parse(event.data);
        } catch (err) {
            return;
        }
        if (!payload) return;
        if (payload.type === 'config') {
            if (state.pendingPatch) return; // 本地有未保存修改时忽略远程刷新
            await loadConfig();
            syncSidebarForProfession();
            if (state.page === 'timetable' && !timetableAvailable()) {
                switchPage('overview');
                return;
            }
            if (state.page === 'overview') renderOverview();
            else if (state.page === 'about') renderAboutPage();
            else if (state.page === 'templates') renderTemplatesPage();
            else if (state.page === 'ai') renderAiPage();
            else if (state.page === 'profile' && !state.editingProfession) renderProfile();
        } else if (payload.type === 'addin') {
            await refreshHealthAndDiagnostics();
        }
    };
    source.onerror = () => {
        // EventSource 会自动重连，这里只更新状态灯
        renderStatusLight();
    };
}

/* ------------------------- 启动 ------------------------- */

document.addEventListener('DOMContentLoaded', () => {
    bindStaticEvents();
    loadAll().then(() => {
        // 支持通过 ?page=ai 等参数深链接到指定页面（加载项「打开桌面端设置」会用到）
        try {
            const initialPage = new URLSearchParams(window.location.search).get('page');
            if (initialPage && PAGE_META[initialPage]) switchPage(initialPage);
        } catch (err) { /* ignore */ }
        connectEvents();
        state.pollTimer = setInterval(async () => {
            await loadHealth();
            if (state.page === 'overview') {
                await loadRecentFiles();
                renderRecentFiles();
            }
        }, 8000);
    });
});
