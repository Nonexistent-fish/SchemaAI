// ========== Word 自定义模板专属模块 ==========
let wordControlsConfig = {};
let isWordRefreshing = false;

Office.onReady(() => {
    if (window.currentHost !== Office.HostType.Word) return;

    // 保存模板按钮
    const saveBtn = document.getElementById("save-template-btn");
    if (saveBtn) {
        saveBtn.addEventListener("click", () => {
            if (window.currentHost !== Office.HostType.Word) return;
            const titleInput = document.getElementById("custom-template-title");
            const descInput = document.getElementById("custom-template-desc");
            if (!titleInput) return;

            const title = titleInput.value.trim();
            const desc = descInput ? descInput.value.trim() : "";

            document.querySelectorAll('.error-flash').forEach(el => el.classList.remove('error-flash'));
            let hasError = false;

            if (!title) {
                const group = titleInput.closest('.input-group');
                if (group) {
                    group.classList.add('error-flash');
                    hasError = true;
                    setTimeout(() => group.classList.remove('error-flash'), 400);
                }
            }

            document.querySelectorAll('.control-item').forEach(item => {
                const ctrlTitleInput = item.querySelector('.control-title-input');
                if (ctrlTitleInput && !ctrlTitleInput.value.trim()) {
                    const headerLeft = ctrlTitleInput.closest('.control-header-left');
                    if (headerLeft) {
                        headerLeft.classList.add('error-flash');
                        hasError = true;
                        setTimeout(() => headerLeft.classList.remove('error-flash'), 400);
                    }
                }
            });

            if (hasError) return;

            CONFIG.customTemplateTitle = title;
            CONFIG.customTemplateDesc = desc;
            const cleanConfig = {};
            const titles = {};
            Object.keys(wordControlsConfig).forEach(tag => {
                cleanConfig[tag] = sanitizeWordConfig(wordControlsConfig[tag]);
                const itemDiv = document.querySelector(`.control-item[data-tag="${tag}"]`);
                if (itemDiv) {
                    const ti = itemDiv.querySelector('.control-title-input');
                    titles[tag] = ti ? ti.value.trim() : '';
                }
            });
            const currentTemplateId = window.__editingTemplateId || (CONFIG.customTemplateData && CONFIG.customTemplateData.templateId) || "";
            CONFIG.customTemplateData = { title, desc, controlsConfig: cleanConfig, titles, host: "Word", templateId: currentTemplateId };
            saveStorage();

            // 从桌面端「模板」页进入编辑时，把配置回写到对应模板
            if (window.__editingTemplateId) {
                var editingId = window.__editingTemplateId;
                window.__editingTemplateId = null;
                try {
                    fetch("/api/templates/save", {
                        method: "POST",
                        headers: { "Content-Type": "application/json" },
                        body: JSON.stringify({ id: editingId, data: CONFIG.customTemplateData })
                    }).catch(function () {});
                } catch (e) { /* ignore */ }
            }

            showStatus("Word 模板已保存", "success");
            switchView("view-home");
        });
    }

    // 编辑模板按钮（加载项主页入口）
    const editBtn = document.getElementById("edit-template-btn");
    if (editBtn) {
        editBtn.addEventListener("click", () => {
            if (window.currentHost !== Office.HostType.Word) return;
            prepareWordTemplateEditView();
        });
    }

    // 刷新控件检测
    const refreshBtn = document.getElementById("refresh-custom-btn");
    if (refreshBtn) {
        refreshBtn.addEventListener("click", () => {
            if (window.currentHost === Office.HostType.Word) refreshWordCustomView();
        });
    }

    // 清空全部控件（二次确认）
    const clearBtn = document.getElementById("clear-controls-btn");
    if (clearBtn) {
        clearBtn.addEventListener("click", requestClearWordControls);
    }

    // AI 自动识别/配置模板
    const aiCustomBtn = document.getElementById("ai-custom-btn");
    if (aiCustomBtn) {
        aiCustomBtn.addEventListener("click", () => {
            if (window.currentHost !== Office.HostType.Word) {
                showStatus("AI 自动识别仅支持 Word 模板", "error");
                return;
            }
            runAiCustomSetup();
        });
    }
});

function cleanCustomTag(raw) {
    let tag = String(raw || "").trim().replace(/[^a-zA-Z0-9_]/g, "_");
    if (!tag) tag = "field";
    if (!/^cc_/.test(tag)) tag = "cc_" + tag;
    return tag;
}

function escHtml(text) {
    return String(text == null ? "" : text)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
}

function setCustomAiStatus(text, type) {
    const el = document.getElementById("custom-ai-status");
    if (!el) return;
    if (!text) {
        el.className = "custom-ai-status";
        el.textContent = "";
        return;
    }
    el.className = "custom-ai-status show " + (type || "pending");
    el.textContent = text;
}

function cleanCellLabel(text) {
    return String(text == null ? "" : text).replace(/\s+/g, "").trim();
}

function isNoiseTableLabel(label) {
    if (!label) return true;
    if (label.length > 16) return true;
    if (/^[（(].*[）)]$/.test(label)) return true;
    if (/^(执行记录|执行|记录|签名|审批|上午|下午|日期|日期时段|时段|序号|备注|合计|总计|小计|星期|时间|节次)$/.test(label)) return true;
    if (/签名|签字|盖章/.test(label)) return true;
    return false;
}

function isPlaceholderCellText(text) {
    return /^[（(].*[）)]$/.test(text);
}

async function collectCustomTemplateInfo() {
    return await Word.run(async (context) => {
        const body = context.document.body;
        const contentControls = context.document.contentControls;
        body.load("text");
        contentControls.load("items/tag, items/title, items/text");
        await context.sync();
        const controls = contentControls.items
            .filter(c => c.tag && c.tag.trim() !== "")
            .map(c => ({
                tag: c.tag.trim(),
                title: c.title || "",
                text: String(c.text || "").replace(/\s+/g, " ").slice(0, 100)
            }));
        const tables = [];
        try {
            const tableColl = context.document.tables;
            tableColl.load("items");
            await context.sync();
            for (let ti = 0; ti < tableColl.items.length; ti++) {
                const table = tableColl.items[ti];
                const rows = table.rows;
                rows.load("items");
                await context.sync();
                const matrix = [];
                for (let ri = 0; ri < rows.items.length; ri++) {
                    const cells = rows.items[ri].cells;
                    cells.load("items");
                    await context.sync();
                    for (let ci = 0; ci < cells.items.length; ci++) {
                        try { cells.items[ci].body.load("text"); } catch (e) { /* ignore */ }
                    }
                    await context.sync();
                    const rowData = [];
                    for (let ci = 0; ci < cells.items.length; ci++) {
                        let text = "";
                        try { text = String(cells.items[ci].body.text || ""); } catch (e) { text = ""; }
                        rowData.push({ row: ri, col: ci, text: text.replace(/\s+/g, " ").trim() });
                    }
                    matrix.push(rowData);
                }
                tables.push({ index: ti, rows: matrix });
                clientLog("表格" + ti + " 行数=" + matrix.length + " 首行=" + JSON.stringify((matrix[0] || []).map(c => c.text)).slice(0, 220));
            }
        } catch (error) {
            clientLog("读取表格结构失败: " + (error && error.message ? error.message : error), "error");
        }
        return {
            text: String(body.text || "").slice(0, 4000),
            controls: controls,
            tables: tables
        };
    });
}

/**
 * 从表格结构识别可填写的字段：
 * 1) 表头式表格（首行全部非空）：数据行中表头列下的空单元格 → “行标签 · 表头”；
 * 2) 表单式表格：标签单元格右侧紧邻的空单元格或括号占位单元格 → 该标签字段。
 */
function detectTableFields(tables) {
    const fields = [];
    const seenTargets = {};
    const addField = (title, target, hint) => {
        const key = target.table + ":" + target.row + ":" + target.col;
        if (seenTargets[key]) return;
        const clean = String(title || "").trim();
        if (!clean) return;
        seenTargets[key] = true;
        fields.push({ title: clean, target: target, hint: hint || "" });
    };
    (tables || []).forEach((table) => {
        const rows = table.rows || [];
        if (!rows.length) return;
        let headerRowIndex = -1;
        if (rows.length > 1 && rows[0].every(c => cleanCellLabel(c.text) !== "")) {
            headerRowIndex = 0;
        }
        if (headerRowIndex === 0) {
            const headers = rows[0].map(c => cleanCellLabel(c.text));
            for (let r = 1; r < rows.length; r++) {
                const rowCells = rows[r];
                const rowLabel = cleanCellLabel(rowCells[0] ? rowCells[0].text : "");
                for (let c = 1; c < headers.length; c++) {
                    const header = headers[c];
                    if (!header || isNoiseTableLabel(header)) continue;
                    const cell = rowCells[c];
                    if (!cell) continue;
                    const val = cleanCellLabel(cell.text);
                    if (val !== "" && !isPlaceholderCellText(val)) continue;
                    const title = rowLabel ? (rowLabel + " · " + header) : header;
                    addField(title, { table: table.index, row: r, col: c }, "表格列");
                }
            }
            return;
        }
        for (let r = 0; r < rows.length; r++) {
            const rowCells = rows[r];
            for (let c = 0; c < rowCells.length; c++) {
                const label = cleanCellLabel(rowCells[c].text);
                if (!label || isNoiseTableLabel(label)) continue;
                let j = c + 1;
                while (j < rowCells.length && cleanCellLabel(rowCells[j].text) === label) j++;
                if (j >= rowCells.length) continue;
                const nextVal = cleanCellLabel(rowCells[j].text);
                if (nextVal !== "" && !isPlaceholderCellText(nextVal)) continue;
                addField(label, { table: table.index, row: r, col: j }, "表格单元格");
            }
        }
    });
    return fields;
}

async function findTableCell(context, tableIndex, rowIndex, colIndex) {
    const tableColl = context.document.tables;
    tableColl.load("items");
    await context.sync();
    const table = tableColl.items[tableIndex];
    if (!table) return null;
    const rows = table.rows;
    rows.load("items");
    await context.sync();
    const row = rows.items[rowIndex];
    if (!row) return null;
    const cells = row.cells;
    cells.load("items");
    await context.sync();
    const cell = cells.items[colIndex];
    if (!cell) return null;
    cell.body.load("text");
    await context.sync();
    return cell;
}

async function insertTableFieldControls(fields) {
    const markers = [];
    // 第一阶段：在目标单元格写入唯一标记（占位文字会被替换）
    try {
        await Word.run(async (context) => {
            for (let fi = 0; fi < fields.length; fi++) {
                const field = fields[fi];
                if (!field.target) continue;
                const cell = await findTableCell(context, field.target.table, field.target.row, field.target.col);
                if (!cell) { clientLog("未找到目标单元格: " + field.title, "warn"); continue; }
                const existing = cleanCellLabel(cell.body.text);
                if (existing !== "" && !isPlaceholderCellText(existing)) {
                    clientLog("跳过非空单元格(" + field.title + "): " + existing.slice(0, 20), "warn");
                    continue;
                }
                const marker = "SAICCIDX" + String(fi + 1).padStart(3, "0") + "Z";
                cell.body.insertText(marker, "Replace");
                field._marker = marker;
                markers.push({ field: field, marker: marker });
            }
            await context.sync();
        });
    } catch (error) {
        clientLog("写入单元格标记失败: " + (error && error.message ? error.message : error), "error");
    }
    clientLog("写入标记数: " + markers.length);
    // 第二阶段：把标记替换为隐藏的内容控件
    let inserted = 0;
    for (let mi = 0; mi < markers.length; mi++) {
        const item = markers[mi];
        try {
            await Word.run(async (context) => {
                const body = context.document.body;
                const found = body.search(item.marker, { matchCase: true });
                found.load("items");
                await context.sync();
                if (!found.items.length) {
                    clientLog("标记未命中: " + item.marker, "warn");
                    return;
                }
                const range = found.items[0];
                const cc = range.insertContentControl();
                cc.tag = item.field.tag;
                cc.title = item.field.title;
                cc.appearance = "Hidden";
                await context.sync();
                try { cc.insertText("", "Replace"); } catch (e) { /* ignore */ }
                await context.sync();
                item.field._inserted = true;
                inserted++;
            });
        } catch (error) {
            clientLog("标记转控件失败(" + item.field.title + "): " + (error && error.message ? error.message : error), "error");
        }
    }
    // 第三阶段：标记法未成功的，尝试直接对单元格正文插入内容控件
    const failed = fields.filter(f => !f._inserted && f._marker === undefined ? false : (!f._inserted && !!f._marker));
    if (failed.length > 0) {
        clientLog("标记法失败 " + failed.length + " 个，尝试直接插入");
        for (const field of failed) {
            try {
                await Word.run(async (context) => {
                    const cell = await findTableCell(context, field.target.table, field.target.row, field.target.col);
                    if (!cell) return;
                    if (!cell.body || typeof cell.body.insertContentControl !== "function") {
                        clientLog("当前 Word 不支持单元格直接插入控件: " + field.title, "error");
                        return;
                    }
                    const cc = cell.body.insertContentControl();
                    cc.tag = field.tag;
                    cc.title = field.title;
                    cc.appearance = "Hidden";
                    await context.sync();
                    try { cc.insertText("", "Replace"); } catch (e) { /* ignore */ }
                    await context.sync();
                    field._inserted = true;
                    inserted++;
                });
            } catch (error) {
                clientLog("直接插入控件失败(" + field.title + "): " + (error && error.message ? error.message : error), "error");
            }
        }
    }
    return inserted;
}

async function insertCustomControlsFromAI(fields) {
    await Word.run(async (context) => {
        const body = context.document.body;
        for (const field of fields) {
            const anchor = String(field.anchor || "").trim();
            if (!anchor) continue;
            const found = body.search(anchor, { matchCase: false, matchWholeWord: false, ignorePunct: true });
            found.load("items");
            await context.sync();
            if (!found.items.length) continue;
            const range = found.items[0];
            const control = range.insertContentControl();
            control.tag = cleanCustomTag(field.tag || field.title);
            control.title = String(field.title || field.tag || "").trim();
            control.appearance = "Hidden";
            await context.sync();
        }
    });
}

async function saveCurrentWordDocument() {
    try {
        await Word.run(async (context) => {
            context.document.save();
            await context.sync();
        });
        clientLog("Word 文档已保存");
        return true;
    } catch (error) {
        clientLog("保存 Word 文档失败: " + (error && error.message ? error.message : error), "warn");
        return false;
    }
}

async function applyCustomControlTitles(titleMap) {
    await Word.run(async (context) => {
        const controls = context.document.contentControls;
        controls.load("items/tag, items/title");
        await context.sync();
        for (const control of controls.items) {
            const tag = (control.tag || "").trim();
            if (titleMap[tag]) control.title = titleMap[tag];
        }
        await context.sync();
    });
}

function parseAIJsonReply(jsonRes) {
    const choice = jsonRes && jsonRes.choices && jsonRes.choices[0];
    let raw = (choice && choice.message) ? (choice.message.content || choice.message.reasoning_content || "") : "";
    raw = String(raw).replace(/<think>[\s\S]*?<\/think>/g, "").trim();
    raw = raw.replace(/\x60{3}(?:json)?|\x60{3}/gi, "").trim();
    const start = raw.indexOf("{");
    const end = raw.lastIndexOf("}");
    if (start !== -1 && end !== -1 && end > start) raw = raw.substring(start, end + 1);
    if (!raw.trim()) throw new Error("AI 未返回内容，请检查「设置 → 模型」接口配置");
    return JSON.parse(raw);
}

async function callTemplateAI(prompt, label) {
    clientLog("AI请求(" + (label || "") + ") 长度=" + prompt.length);
    const jsonRes = await requestAIChat({
        messages: [{ role: "user", content: prompt }],
        max_tokens: 5000,
        temperature: 0.2
    });
    const parsed = parseAIJsonReply(jsonRes);
    clientLog("AI返回(" + (label || "") + "): 字段数=" + ((parsed && parsed.controls) ? parsed.controls.length : 0) + " 标题=" + ((parsed && parsed.title) || ""));
    return parsed;
}

function buildProfessionContextForAI() {
    const data = getProfessionDataOptions();
    return {
        dataOptions: data.options.map(function (o) { return { ref: o.ref, label: o.label, value: o.value }; }),
        note: "dataOptions 为当前职业已填写的资料项，仅用于判断字段与资料的匹配关系（fixed/choice）及理解上下文；ref 可用于 fixedRef；同类多项资料可用 inputType=choice 让用户选择"
    };
}

function longTextHeuristic(title) {
    return /(目的|目标|内容|重点|难点|总结|反思|后记|过程|描述|说明|计划|方案|简介|介绍|分析|评价|建议|步骤|流程|要求|备注)/.test(String(title || ""));
}

// 通用资料项匹配：字段名与当前职业资料项的标签匹配时返回对应 ref（多项列表型资料不默认绑定固定值）
function roughFixedRef(title, data) {
    const norm = function (s) { return String(s || "").replace(/\s+/g, "").replace(/[：:（）()]/g, ""); };
    const t = norm(title);
    if (!t) return "";
    let best = "";
    let bestScore = 0;
    for (const o of (data.options || [])) {
        if (!o || o.ref.indexOf("course:") === 0 || o.ref.indexOf("class:") === 0) continue;
        if (String(o.value || "").trim() === "") continue;
        const labelFull = norm(o.label);
        const labelCore = norm(String(o.label || "").split("·").pop());
        let score = 0;
        if (labelFull === t || labelCore === t) score = 10;
        else if (t.length >= 2 && labelFull && labelFull.indexOf(t) !== -1) score = 8;
        else if (t.length >= 2 && labelCore && (labelCore.indexOf(t) !== -1 || t.indexOf(labelCore) !== -1)) score = 6;
        if (score > bestScore) { bestScore = score; best = o.ref; }
    }
    return best;
}

// 通用列表型资料匹配：同类多项资料（如课程/班级列表），返回其全部可选值
function roughListMatch(title, data) {
    const norm = function (s) { return String(s || "").replace(/\s+/g, "").replace(/[：:（）()]/g, ""); };
    const t = norm(title);
    if (!t) return null;
    const groups = {};
    (data.options || []).forEach(function (o) {
        const m = /^(course|class):/.exec(o.ref || "");
        if (!m) return;
        const key = m[1];
        if (!groups[key]) groups[key] = { label: norm(o.label), values: [] };
        if (String(o.value || "").trim() !== "") groups[key].values.push(String(o.value));
    });
    for (const key in groups) {
        const g = groups[key];
        if (g.values.length && g.label && (t.indexOf(g.label) !== -1 || g.label.indexOf(t) !== -1)) {
            return g.values;
        }
    }
    return null;
}

function buildDecisionPrompt(info, fields, mode) {
    const context = buildProfessionContextForAI();
    const fieldList = fields.map(function (f) { return { tag: f.tag, title: f.title || "" }; });
    let prompt = "你是 Word 模板配置助手，负责把任意类型的 Word 模板配置成可自动填写的模板。请根据模板字段、模板正文和“当前职业资料”，为每个字段决定最合适的填写方式，并生成模板标题与描述。\n";
    prompt += "当前职业资料：" + JSON.stringify(context) + "\n";
    prompt += "字段列表（tag 固定不可改）：" + JSON.stringify(fieldList) + "\n";
    prompt += "决策规则：\n" +
        "1. 先对比职业资料：字段含义与 dataOptions 中某个单项资料匹配时，mode=\"fixed\"，fixedRef=对应资料项的 ref，不需要写 prompt。\n" +
        "2. 字段对应 dataOptions 中同类多项资料（例如多个可选值）时，mode=\"input\"，inputType=\"choice\"，choices 使用资料中的值，让用户在填写时选择。\n" +
        "3. 字段与资料不匹配、但需要用户每次填写时（如标题、名称、日期、编号、签名等），mode=\"input\"，inputType=\"text\"。\n" +
        "4. 其余需要 AI 生成内容的字段：mode=\"ai\"，prompt 写明该字段应生成什么内容（结合当前职业资料与用户已填写的参考信息，简洁明确）；并给出建议字数 words（正整数；短字段约 20-40，一般内容约 60-120，长段内容约 120-200，避免过大）；同时判断是否长段输出文本：长段文本（如描述、说明、总结、方案、计划、正文段落等）thinking=true，简短短语/名称/编号类字段 thinking=false。\n" +
        "5. 确实无需填写也无需生成的字段：mode=\"none\"。\n" +
        "6. title 保留或优化字段中文名称；tag 必须原样返回。\n" +
        "7. prompt 必须是通用、中性的业务表述：只描述该字段应生成/填写什么内容以及可参考的其他字段（用字段名称），不要假设具体行业或职业，不要复述职业资料里的具体值/头衔，也不要固定出现“教学、教案、课程、班级、教师、学生、实训、教材”等教育场景字样（除非字段标题本身包含该词）。\n";
    prompt += "只输出 JSON：{\"title\":\"模板标题\",\"desc\":\"模板描述\",\"controls\":[{\"tag\":\"字段tag\",\"title\":\"字段名称\",\"mode\":\"fixed|input|ai|none\",\"fixedRef\":\"资料ref（仅fixed）\",\"fixedValue\":\"自定义固定内容（仅fixed且无ref）\",\"inputType\":\"text|choice（仅input）\",\"choices\":[\"选项（仅input+choice）\"],\"prompt\":\"填写要求（仅ai）\",\"thinking\":true,\"words\":120}]}\n";
    prompt += "模板正文摘要：" + String(info.text || "").slice(0, 1800);
    return prompt;
}

function applyAIDecisionToConfig(field, ai, data) {
    ai = ai || {};
    const title = String(field.title || ai.title || field.tag || "").trim();
    const validRefs = {};
    (data.options || []).forEach(function (o) {
        if (String(o.value || "").trim() !== "") validRefs[o.ref] = o;
    });
    let mode = ai.mode;
    if (["fixed", "input", "ai", "none"].indexOf(mode) === -1) mode = "";
    const roughRef = roughFixedRef(title, data);
    const roughList = roughListMatch(title, data);
    if (!mode) {
        if (roughRef) mode = "fixed";
        else if (roughList) mode = "input";
        else if (/(日期|时间|编号|序号|签名|审批)/.test(title)) mode = "input";
        else mode = "ai";
    }
    let cfg = null;
    if (mode === "fixed") {
        let ref = String(ai.fixedRef || "").trim();
        if (!validRefs[ref]) ref = roughRef;
        if (ref && validRefs[ref]) {
            cfg = sanitizeWordConfig({
                inputType: "fixed", fixedRef: ref, fixedValue: String(validRefs[ref].value || ""),
                aiEnabled: false, displayText: title
            });
        } else {
            const val = String(ai.fixedValue || "").trim();
            if (val) {
                cfg = sanitizeWordConfig({ inputType: "fixed", fixedRef: "", fixedValue: val, aiEnabled: false, displayText: title });
            } else {
                mode = "ai";
            }
        }
    }
    if (!cfg && mode === "input") {
        let choices = [];
        const aiChoices = Array.isArray(ai.choices) ? ai.choices.map(function (v) { return String(v || "").trim(); }).filter(Boolean) : [];
        if (roughList && roughList.length) choices = roughList.slice();
        else if (aiChoices.length) choices = aiChoices;
        if (choices.length >= 2) {
            cfg = sanitizeWordConfig({
                inputType: "manual", manualSubType: "choice",
                choiceType: choices.length > 3 ? "dropdown" : "single",
                choiceOptions: choices.slice(0, 30),
                choiceDefaultIndex: 0,
                aiEnabled: false, displayText: title
            });
        } else {
            cfg = sanitizeWordConfig({
                inputType: "manual", manualSubType: "text",
                aiEnabled: false, displayText: ai.displayText || ("请输入" + title)
            });
        }
    }
    if (!cfg && mode === "none") {
        cfg = sanitizeWordConfig({ inputType: "none", aiEnabled: false, displayText: title });
    }
    if (!cfg) {
        let prompt = String(ai.prompt || "").trim();
        if (!prompt) prompt = "请根据当前职业资料与已填写内容生成“" + title + "”的内容，简洁明确。";
        let thinking = false;
        if (typeof ai.thinking === "boolean") thinking = ai.thinking;
        else thinking = longTextHeuristic(title);
        let words = parseInt(ai.words, 10);
        if (!(words > 0)) words = thinking ? 150 : 40;
        words = Math.max(10, Math.min(words, 2000));
        cfg = sanitizeWordConfig({
            inputType: "none", aiEnabled: true, aiPrompt: prompt,
            thinkingMode: thinking, wordCount: words, displayText: title
        });
    }
    return { title: title, cfg: cfg };
}

async function requestAnchorFieldsAI(info) {
    const prompt = "你是 Word 模板配置助手。当前模板没有内容控件，也没有可识别的表格空位。请从正文中识别需要填写的字段，返回 anchor（正文中用于定位的原文片段，必须原样出现在正文中）、tag（英文 cc_ 前缀）、title。\n" +
        "只输出 JSON：{\"controls\":[{\"tag\":\"\",\"title\":\"\",\"anchor\":\"\"}]}\n" +
        "模板正文摘要：" + String(info.text || "").slice(0, 1800);
    return await callTemplateAI(prompt, "anchor");
}

function collectWordTemplateData() {
    const titleInput = document.getElementById("custom-template-title");
    const descInput = document.getElementById("custom-template-desc");
    const title = titleInput ? titleInput.value.trim() : "";
    const desc = descInput ? descInput.value.trim() : "";
    const cleanConfig = {};
    const titles = {};
    Object.keys(wordControlsConfig).forEach(function (tag) {
        cleanConfig[tag] = sanitizeWordConfig(wordControlsConfig[tag]);
        const itemDiv = document.querySelector('.control-item[data-tag="' + tag + '"]');
        if (itemDiv) {
            const ti = itemDiv.querySelector('.control-title-input');
            titles[tag] = ti ? ti.value.trim() : "";
        } else {
            titles[tag] = (wordControlsConfig[tag] && wordControlsConfig[tag].displayText) || "";
        }
    });
    const templateId = window.__editingTemplateId || (CONFIG.customTemplateData && CONFIG.customTemplateData.templateId) || "";
    return { title: title, desc: desc, controlsConfig: cleanConfig, titles: titles, host: "Word", templateId: templateId };
}

function requestClearWordControls() {
    if (window.currentHost !== Office.HostType.Word) return;
    Word.run(async (context) => {
        const ccs = context.document.contentControls;
        ccs.load("items");
        await context.sync();
        return ccs.items.length;
    }).then(function (count) {
        if (!count) {
            updateClearButtonState(false);
            return;
        }
        showConfirmDialog("清空全部控件", "确定清空文档中的全部 " + count + " 个内容控件吗？清空后可使用 AI 自动识别重新生成。", function () {
            performClearWordControls();
        }, "清空");
    }).catch(function (error) {
        clientLog("读取控件数量失败: " + (error && error.message ? error.message : error), "error");
    });
}

async function performClearWordControls() {
    try {
        let removed = 0;
        await Word.run(async (context) => {
            const ccs = context.document.contentControls;
            ccs.load("items");
            await context.sync();
            for (let i = 0; i < ccs.items.length; i++) {
                try {
                    ccs.items[i].delete(false);
                    removed++;
                } catch (e) {
                    clientLog("删除控件失败: " + (e && e.message ? e.message : e), "warn");
                }
            }
            await context.sync();
        });
        clientLog("已清空控件数: " + removed);
        wordControlsConfig = {};
        await saveCurrentWordDocument();
        setCustomAiStatus("", "");
        await refreshWordCustomView();
        // 同步清空模板里保存的控件配置，避免下次使用模板时残留旧字段
        const tplData = collectWordTemplateData();
        CONFIG.customTemplateTitle = tplData.title;
        CONFIG.customTemplateDesc = tplData.desc;
        CONFIG.customTemplateData = tplData;
        saveStorage();
        if (window.__editingTemplateId) {
            try {
                await fetch("/api/templates/save", {
                    method: "POST",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({ id: window.__editingTemplateId, data: tplData })
                });
            } catch (e) {
                clientLog("清空后写回模板配置失败: " + (e && e.message ? e.message : e), "error");
            }
        }
    } catch (error) {
        const msg = (error && error.message) ? error.message : String(error);
        clientLog("清空控件失败: " + msg, "error");
        setCustomAiStatus("清空控件失败：" + msg, "error");
    }
}

async function runAiCustomSetup() {
    const btn = document.getElementById("ai-custom-btn");
    if (!CONFIG.url) {
        setCustomAiStatus("请先在桌面端「设置 → 模型」中配置 AI 接口", "error");
        return;
    }
    if (btn) { btn.disabled = true; btn.classList.add("loading"); }
    setCustomAiStatus("", "");
    try {
        clientLog("AI自动识别开始");
        let info = await collectCustomTemplateInfo();
        const hasControls = info.controls && info.controls.length > 0;
        let fields = [];
        let insertedByTable = false;
        if (hasControls) {
            fields = info.controls.map(function (c) { return { tag: cleanCustomTag(c.tag), title: c.title || "" }; });
        } else {
            const tableFields = detectTableFields(info.tables || []);
            clientLog("表格识别字段数: " + tableFields.length + (tableFields.length ? " -> " + tableFields.map(function (f) { return f.title; }).join("、") : ""));
            if (tableFields.length > 0) {
                tableFields.forEach(function (f, i) { f.tag = "cc_field_" + (i + 1); });
                const inserted = await insertTableFieldControls(tableFields);
                clientLog("表格控件插入结果: " + inserted + "/" + tableFields.length);
                if (inserted > 0) {
                    insertedByTable = true;
                    info = await collectCustomTemplateInfo();
                    fields = tableFields.filter(function (f) { return f._inserted; }).map(function (f) { return { tag: f.tag, title: f.title }; });
                    if (!fields.length) {
                        fields = info.controls.map(function (c) { return { tag: cleanCustomTag(c.tag), title: c.title || "" }; });
                    }
                }
            }
            if (!insertedByTable) {
                const anchorAI = await requestAnchorFieldsAI(info);
                const anchorControls = (anchorAI && Array.isArray(anchorAI.controls)) ? anchorAI.controls : [];
                const insertFields = anchorControls.filter(function (f) { return f && f.anchor; });
                if (!insertFields.length) throw new Error("AI 未能从正文中识别出可添加控件的位置");
                await insertCustomControlsFromAI(insertFields);
                info = await collectCustomTemplateInfo();
                fields = info.controls.map(function (c) { return { tag: cleanCustomTag(c.tag), title: c.title || "" }; });
                if (!fields.length) throw new Error("AI 未能在文档中添加内容控件");
            }
        }
        if (!fields.length) throw new Error("未识别到可配置的字段");

        // 结合当前职业资料，让 AI 决定 fixed / input / ai / none 以及思考模式
        const decision = await callTemplateAI(buildDecisionPrompt(info, fields, hasControls ? "existing" : "table"), "decision");
        const aiControls = (decision && Array.isArray(decision.controls)) ? decision.controls : [];
        const aiByTag = {};
        aiControls.forEach(function (c) { if (c && c.tag) aiByTag[cleanCustomTag(c.tag)] = c; });
        const data = getProfessionDataOptions();
        wordControlsConfig = {};
        const titleMap = {};
        fields.forEach(function (field, idx) {
            const ai = aiByTag[field.tag] || aiControls[idx] || {};
            const applied = applyAIDecisionToConfig(field, ai, data);
            wordControlsConfig[field.tag] = applied.cfg;
            titleMap[field.tag] = applied.title;
        });
        await applyCustomControlTitles(titleMap);
        const docSaved = await saveCurrentWordDocument();

        const titleInput = document.getElementById("custom-template-title");
        const descInput = document.getElementById("custom-template-desc");
        const aiTitle = String((decision && decision.title) || "").trim();
        const aiDesc = String((decision && decision.desc) || "").trim();
        if (titleInput && !titleInput.value.trim() && aiTitle) titleInput.value = aiTitle;
        if (titleInput && !titleInput.value.trim()) titleInput.value = "自定义模板";
        if (descInput && !descInput.value.trim() && aiDesc) descInput.value = aiDesc;

        await refreshWordCustomView();
        clientLog("AI自动识别完成: 字段=" + fields.length + " 文档已保存=" + docSaved);
        if (!docSaved) {
            setCustomAiStatus("Word 文档保存失败：请按 Ctrl+S 保存文档后，再点击下方「保存配置」。", "error");
            return;
        }
        setCustomAiStatus("", "");
        // 静默保存配置到当前模板，保持在配置模板页面
        const tplData = collectWordTemplateData();
        CONFIG.customTemplateTitle = tplData.title;
        CONFIG.customTemplateDesc = tplData.desc;
        CONFIG.customTemplateData = tplData;
        saveStorage();
        if (window.__editingTemplateId) {
            try {
                await fetch("/api/templates/save", {
                    method: "POST",
                    headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({ id: window.__editingTemplateId, data: tplData })
                });
            } catch (e) {
                clientLog("AI配置写入模板失败: " + (e && e.message ? e.message : e), "error");
            }
        }
    } catch (error) {
        const msg = (error && error.message) ? error.message : String(error);
        clientLog("AI自动识别失败: " + msg, "error");
        setCustomAiStatus("AI 识别失败：" + msg, "error");
    } finally {
        if (btn) { btn.disabled = false; btn.classList.remove("loading"); }
    }
}

// 从桌面端「模板」页进入编辑时：回填标题/描述与控件配置，并打开配置页
function prepareWordTemplateEditView() {
    const titleInput = document.getElementById("custom-template-title");
    const descInput = document.getElementById("custom-template-desc");
    if (titleInput) titleInput.value = CONFIG.customTemplateTitle || (CONFIG.customTemplateData && CONFIG.customTemplateData.title) || "";
    if (descInput) descInput.value = CONFIG.customTemplateDesc || (CONFIG.customTemplateData && CONFIG.customTemplateData.desc) || "";
    if (CONFIG.customTemplateData && CONFIG.customTemplateData.controlsConfig) {
        const saved = CONFIG.customTemplateData.controlsConfig;
        wordControlsConfig = {};
        Object.keys(saved).forEach(tag => { wordControlsConfig[tag] = sanitizeWordConfig(saved[tag]); });
    } else {
        wordControlsConfig = {};
    }
    switchView("view-custom");
    refreshWordCustomView();
}

function sanitizeWordConfig(cfg) {
    const def = {
        inputType: 'none', manualSubType: 'boolean', aiEnabled: false, aiSkillId: 'custom', aiPrompt: '',
        fixedRef: '', fixedValue: '',
        wordCount: 0,
        thinkingMode: false, displayText: '', booleanText: '',
        falseAction: 'none', falseActionFixedText: '', trueAction: 'none', trueActionFixedText: '',
        booleanDefault: 'none', choiceType: 'single',
        choiceOptions: ['选项1', '选项2'], choiceDefaultIndex: 0, choiceDefaultIndexes: [],
        images: [], autoInputText: '', generateCaption: false, truePrompt: '', falsePrompt: ''
    };
    const clean = {};
    Object.keys(def).forEach(key => {
        let value = cfg[key];
        if (value === undefined || value === null) { clean[key] = def[key]; return; }
        if (Array.isArray(def[key])) {
            if (!Array.isArray(value)) clean[key] = def[key];
            else {
                clean[key] = value.map(item => typeof item === 'string' ? item.trim() : item);
                if (key === 'choiceOptions' && clean[key].length < 2) clean[key] = def[key];
            }
        } else if (typeof def[key] === 'boolean') {
            clean[key] = !!value;
        } else if (typeof def[key] === 'number') {
            clean[key] = isNaN(Number(value)) ? def[key] : Number(value);
        } else {
            clean[key] = typeof value === 'string' ? value.trim() : value;
        }
    });
    return clean;
}

function updateClearButtonState(hasControls) {
    const btn = document.getElementById("clear-controls-btn");
    if (!btn) return;
    btn.disabled = !hasControls;
    btn.style.opacity = hasControls ? "1" : "0.35";
}

function resetAiBigButton() {
    const btn = document.getElementById("ai-custom-btn");
    if (!btn) return;
    btn.classList.remove("loading");
    btn.disabled = false;
}

async function refreshWordCustomView() {
    if (isWordRefreshing || window.currentHost !== Office.HostType.Word) return;
    isWordRefreshing = true;

    const listContainer = document.getElementById("custom-controls-list");
    const emptyState = document.getElementById("custom-empty-state");
    if (!listContainer || !emptyState) { isWordRefreshing = false; return; }

    listContainer.innerHTML = '';
    listContainer.style.display = 'none';
    emptyState.style.display = 'none';

    try {
        const groups = {};
        await Word.run(async (context) => {
            const contentControls = context.document.contentControls;
            contentControls.load('items/tag, items/title');
            await context.sync();

            const controlsWithTag = contentControls.items.filter(c => c.tag && c.tag.trim() !== '');
            if (controlsWithTag.length === 0) {
                emptyState.style.display = 'block';
                updateClearButtonState(false);
                resetAiBigButton();
                return;
            }

            controlsWithTag.forEach(c => {
                const tag = c.tag.trim();
                if (!groups[tag]) groups[tag] = { tag, title: c.title || '', controls: [] };
                groups[tag].controls.push(c);
            });
        });

        if (Object.keys(groups).length === 0) {
            emptyState.style.display = 'block';
            updateClearButtonState(false);
            resetAiBigButton();
            isWordRefreshing = false;
            return;
        }

        listContainer.style.display = 'block';
        emptyState.style.display = 'none';
        updateClearButtonState(true);

        Object.keys(groups).forEach(tag => {
            const group = groups[tag];
            wordControlsConfig[tag] = sanitizeWordConfig(wordControlsConfig[tag] || {});
            const cfg = wordControlsConfig[tag];

            const itemDiv = document.createElement('div');
            itemDiv.className = 'control-item';
            itemDiv.setAttribute('data-tag', tag);

            const headerDiv = document.createElement('div');
            headerDiv.className = 'control-header';
            const headerLeft = document.createElement('div');
            headerLeft.className = 'control-header-left';
            const titleInput = document.createElement('input');
            titleInput.type = 'text';
            titleInput.value = group.title;
            titleInput.placeholder = '标题';
            titleInput.className = 'control-title-input';
            titleInput.addEventListener('input', () => { group.title = titleInput.value; });
            const tagSpan = document.createElement('span');
            tagSpan.className = 'control-tag';
            tagSpan.textContent = tag;
            headerLeft.appendChild(titleInput);
            headerLeft.appendChild(tagSpan);

            const arrowSvg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
            arrowSvg.setAttribute('viewBox', '0 0 24 24');
            arrowSvg.setAttribute('stroke', 'currentColor');
            arrowSvg.setAttribute('stroke-width', '2');
            arrowSvg.setAttribute('fill', 'none');
            arrowSvg.setAttribute('stroke-linecap', 'round');
            arrowSvg.classList.add('control-arrow');
            const polyline = document.createElementNS('http://www.w3.org/2000/svg', 'polyline');
            polyline.setAttribute('points', '6 9 12 15 18 9');
            arrowSvg.appendChild(polyline);
            headerDiv.appendChild(headerLeft);
            headerDiv.appendChild(arrowSvg);
            headerDiv.addEventListener('click', (e) => {
                if (e.target.tagName === 'INPUT') return;
                itemDiv.classList.toggle('expanded');
            });

            const bodyDiv = document.createElement('div');
            bodyDiv.className = 'control-body';

            const rowDiv = document.createElement('div');
            rowDiv.className = 'control-section-row';
            const inputLabel = document.createElement('label');
            inputLabel.textContent = '输入框内容';
            const inputTypeSelect = document.createElement('select');
            inputTypeSelect.className = 'custom-select-mini input-type-select';
            inputTypeSelect.innerHTML = '<option value="none">无</option><option value="manual">手动输入</option><option value="fixed">固定</option>';
            inputTypeSelect.value = cfg.inputType;
            const typeLabel = document.createElement('label');
            typeLabel.textContent = '类型';
            const manualTypeSelect = document.createElement('select');
            manualTypeSelect.className = 'custom-select-mini manual-sub-type-select';
            manualTypeSelect.innerHTML = `
                <option value="boolean">布尔值</option>
                <option value="choice">选择</option>
                <option value="text">文本</option>
                <option value="image">图片</option>
            `;
            manualTypeSelect.value = cfg.manualSubType;
            const choiceTypeLabel = document.createElement('label');
            choiceTypeLabel.textContent = '选择类型';
            const choiceTypeSelect = document.createElement('select');
            choiceTypeSelect.className = 'custom-select-mini choice-type-select';
            choiceTypeSelect.innerHTML = `
                <option value="single">单选</option>
                <option value="multiple">多选</option>
                <option value="dropdown">下拉菜单</option>
            `;
            choiceTypeSelect.value = cfg.choiceType;
            const showManual = cfg.inputType === 'manual';
            typeLabel.style.display = showManual ? '' : 'none';
            manualTypeSelect.style.display = showManual ? '' : 'none';
            const showChoiceType = showManual && cfg.manualSubType === 'choice';
            choiceTypeLabel.style.display = showChoiceType ? '' : 'none';
            choiceTypeSelect.style.display = showChoiceType ? '' : 'none';
            rowDiv.appendChild(inputLabel);
            rowDiv.appendChild(inputTypeSelect);
            rowDiv.appendChild(typeLabel);
            rowDiv.appendChild(manualTypeSelect);
            rowDiv.appendChild(choiceTypeLabel);
            rowDiv.appendChild(choiceTypeSelect);

            const inputSectionTitle = document.createElement('div');
            inputSectionTitle.className = 'control-section-title';
            inputSectionTitle.textContent = '输入框设置';
            bodyDiv.appendChild(inputSectionTitle);

            const inputSubContainer = document.createElement('div');
            inputSubContainer.className = 'control-sub-item';
            inputSubContainer.appendChild(rowDiv);

            const manualOptionsContainer = document.createElement('div');
            manualOptionsContainer.className = 'manual-options-container';
            inputSubContainer.appendChild(manualOptionsContainer);

            const autoInputGroup = document.createElement('div');
            autoInputGroup.className = 'input-group';
            autoInputGroup.style.display = (cfg.inputType === 'none' && !cfg.aiEnabled) ? '' : 'none';
            const autoLabel = document.createElement('label');
            autoLabel.textContent = '自动输入';
            const autoInput = document.createElement('input');
            autoInput.type = 'text';
            autoInput.className = 'auto-input-text';
            autoInput.value = cfg.autoInputText;
            autoInput.addEventListener('input', () => { cfg.autoInputText = autoInput.value; });
            autoInputGroup.appendChild(autoLabel);
            autoInputGroup.appendChild(autoInput);
            inputSubContainer.appendChild(autoInputGroup);
            bodyDiv.appendChild(inputSubContainer);

            // AI 设置
            const aiSectionTitle = document.createElement('div');
            aiSectionTitle.className = 'control-section-title';
            aiSectionTitle.style.display = (cfg.inputType === 'fixed') ? 'none' : 'flex';
            aiSectionTitle.style.alignItems = 'center';
            aiSectionTitle.style.justifyContent = 'space-between';
            const aiTitleText = document.createElement('span');
            aiTitleText.textContent = '设置';
            const aiSwitch = document.createElement('label');
            aiSwitch.className = 'switch';
            const aiCheckbox = document.createElement('input');
            aiCheckbox.type = 'checkbox';
            aiCheckbox.className = 'ai-checkbox';
            aiCheckbox.checked = cfg.aiEnabled;
            const aiSlider = document.createElement('span');
            aiSlider.className = 'slider round';
            aiSwitch.appendChild(aiCheckbox);
            aiSwitch.appendChild(aiSlider);
            aiSectionTitle.appendChild(aiTitleText);
            aiSectionTitle.appendChild(aiSwitch);
            bodyDiv.appendChild(aiSectionTitle);

            const aiSubContainer = document.createElement('div');
            aiSubContainer.className = 'control-sub-item';

            const aiSettingsDiv = document.createElement('div');
            aiSettingsDiv.className = 'ai-settings';
            aiSettingsDiv.style.display = cfg.aiEnabled ? 'block' : 'none';

            const generalPromptGroup = document.createElement('div');
            generalPromptGroup.className = 'input-group';
            generalPromptGroup.style.marginTop = '8px';
            const generalPromptLabel = document.createElement('label');
            generalPromptLabel.textContent = 'AI提示词';
            const generalPromptInput = document.createElement('input');
            generalPromptInput.type = 'text';
            generalPromptInput.className = 'ai-prompt-input';
            generalPromptInput.placeholder = '输入提示词...';
            generalPromptInput.value = cfg.aiPrompt || '';
            generalPromptInput.addEventListener('input', () => { cfg.aiPrompt = generalPromptInput.value; });
            generalPromptGroup.appendChild(generalPromptLabel);
            generalPromptGroup.appendChild(generalPromptInput);
            aiSettingsDiv.appendChild(generalPromptGroup);

            const wordGroup = document.createElement('div');
            wordGroup.className = 'input-group';
            wordGroup.style.marginTop = '8px';
            const wordLabel = document.createElement('label');
            wordLabel.textContent = '字数要求（字）';
            const wordInput = document.createElement('input');
            wordInput.type = 'number';
            wordInput.min = '0';
            wordInput.step = '10';
            wordInput.className = 'word-count-input';
            wordInput.placeholder = '如 120；留空或 0 表示不限';
            wordInput.value = (Number(cfg.wordCount) > 0) ? String(cfg.wordCount) : '';
            wordInput.addEventListener('input', () => {
                const v = parseInt(wordInput.value, 10);
                cfg.wordCount = (isNaN(v) || v < 0) ? 0 : v;
            });
            wordGroup.appendChild(wordLabel);
            wordGroup.appendChild(wordInput);
            aiSettingsDiv.appendChild(wordGroup);

            const thinkRow = document.createElement('div');
            thinkRow.style.display = 'flex';
            thinkRow.style.alignItems = 'center';
            thinkRow.style.gap = '8px';
            thinkRow.style.marginTop = '12px';
            const thinkLabel = document.createElement('label');
            thinkLabel.textContent = '思考模式';
            const thinkSwitch = document.createElement('label');
            thinkSwitch.className = 'switch';
            const thinkCheckbox = document.createElement('input');
            thinkCheckbox.type = 'checkbox';
            thinkCheckbox.className = 'thinking-checkbox';
            thinkCheckbox.checked = cfg.thinkingMode;
            const thinkSlider = document.createElement('span');
            thinkSlider.className = 'slider round';
            thinkSwitch.appendChild(thinkCheckbox);
            thinkSwitch.appendChild(thinkSlider);
            thinkRow.appendChild(thinkLabel);
            thinkRow.appendChild(thinkSwitch);
            aiSettingsDiv.appendChild(thinkRow);

            const booleanPromptsContainer = document.createElement('div');
            booleanPromptsContainer.style.display = 'none';
            booleanPromptsContainer.innerHTML = `
                <div class="input-group" style="margin-top:8px;" data-prompt-type="true">
                    <label>true 提示词</label>
                    <input type="text" class="true-prompt-input" placeholder="true 提示词...">
                </div>
                <div class="input-group" data-prompt-type="false">
                    <label>false 提示词</label>
                    <input type="text" class="false-prompt-input" placeholder="false 提示词...">
                </div>
            `;
            aiSettingsDiv.appendChild(booleanPromptsContainer);
            aiSubContainer.appendChild(aiSettingsDiv);
            aiSubContainer.style.display = (cfg.inputType === 'fixed') ? 'none' : '';
            bodyDiv.appendChild(aiSubContainer);

            function renderFixedOptionsUI() {
                const data = getProfessionDataOptions();
                const wrap = document.createElement('div');
                wrap.className = 'fixed-options';
                const hint = document.createElement('div');
                hint.className = 'fixed-options-hint';
                hint.textContent = '选择当前职业资料项，或直接填写固定内容';
                const row = document.createElement('div');
                row.className = 'fixed-options-row';
                const select = document.createElement('select');
                select.className = 'custom-select-mini fixed-ref-select';
                let html = '<option value="">自定义固定内容</option>';
                data.options.forEach(function (o) {
                    html += '<option value="' + escHtml(o.ref) + '">' + escHtml(o.label + '：' + (o.value || '（空）')) + '</option>';
                });
                select.innerHTML = html;
                let currentRef = String(cfg.fixedRef || '');
                if (currentRef && !data.options.some(function (o) { return o.ref === currentRef; })) {
                    currentRef = '';
                    cfg.fixedRef = '';
                }
                select.value = currentRef;
                const input = document.createElement('input');
                input.type = 'text';
                input.className = 'fixed-value-input';
                input.placeholder = '固定内容（可自行填写）';
                input.value = currentRef ? resolveFixedConfigValue(cfg) : String(cfg.fixedValue || '');
                select.addEventListener('change', function () {
                    cfg.fixedRef = select.value || '';
                    if (cfg.fixedRef) {
                        const val = resolveFixedConfigValue(cfg);
                        cfg.fixedValue = val;
                        input.value = val;
                    }
                });
                input.addEventListener('input', function () {
                    if (select.value) {
                        select.value = '';
                        cfg.fixedRef = '';
                    }
                    cfg.fixedValue = input.value;
                });
                row.appendChild(select);
                row.appendChild(input);
                wrap.appendChild(hint);
                wrap.appendChild(row);
                manualOptionsContainer.appendChild(wrap);
            }

            function renderManualSubUI() {
                manualOptionsContainer.innerHTML = '';
                if (cfg.inputType === 'fixed') { renderFixedOptionsUI(); return; }
                if (cfg.inputType !== 'manual') return;

                if (cfg.manualSubType === 'boolean') {
                    const booleanDiv = document.createElement('div');
                    booleanDiv.className = 'boolean-fields';
                    const actionsRow = document.createElement('div');
                    actionsRow.className = 'boolean-actions-row';

                    function createActionItem(labelText, actionKey) {
                        const item = document.createElement('div');
                        item.className = 'boolean-action-item';
                        const lbl = document.createElement('label');
                        lbl.textContent = labelText;
                        const selectEl = document.createElement('select');
                        selectEl.className = `custom-select-mini ${actionKey}-action-select`;
                        selectEl.innerHTML = '<option value="none">无</option><option value="fixed">固定值</option><option value="ai">接入AI</option>';
                        selectEl.value = cfg[actionKey];
                        const fixedInput = document.createElement('input');
                        fixedInput.type = 'text';
                        fixedInput.className = 'fixed-value-input';
                        fixedInput.placeholder = '固定值文本';
                        fixedInput.value = cfg[actionKey + 'FixedText'];
                        fixedInput.style.display = (selectEl.value === 'fixed') ? 'block' : 'none';
                        selectEl.addEventListener('change', () => {
                            cfg[actionKey] = selectEl.value;
                            fixedInput.style.display = (selectEl.value === 'fixed') ? 'block' : 'none';
                            updateBooleanPrompts();
                        });
                        fixedInput.addEventListener('input', () => { cfg[actionKey + 'FixedText'] = fixedInput.value; });
                        item.appendChild(lbl);
                        item.appendChild(selectEl);
                        item.appendChild(fixedInput);
                        return item;
                    }
                    actionsRow.appendChild(createActionItem('false 执行', 'falseAction'));
                    actionsRow.appendChild(createActionItem('true 执行', 'trueAction'));
                    booleanDiv.appendChild(actionsRow);
                    const defaultGroup = document.createElement('div');
                    defaultGroup.className = 'input-group';
                    const defaultLabel = document.createElement('label');
                    defaultLabel.textContent = '默认值';
                    const defaultSelect = document.createElement('select');
                    defaultSelect.className = 'custom-select-mini';
                    defaultSelect.innerHTML = '<option value="none">无</option><option value="true">true</option><option value="false">false</option>';
                    defaultSelect.value = cfg.booleanDefault;
                    defaultSelect.addEventListener('change', () => { cfg.booleanDefault = defaultSelect.value; });
                    defaultGroup.appendChild(defaultLabel);
                    defaultGroup.appendChild(defaultSelect);
                    booleanDiv.appendChild(defaultGroup);
                    manualOptionsContainer.appendChild(booleanDiv);

                    const truePromptInput = booleanPromptsContainer.querySelector('.true-prompt-input');
                    const falsePromptInput = booleanPromptsContainer.querySelector('.false-prompt-input');
                    truePromptInput.value = cfg.truePrompt || '';
                    falsePromptInput.value = cfg.falsePrompt || '';
                    truePromptInput.addEventListener('input', () => { cfg.truePrompt = truePromptInput.value; });
                    falsePromptInput.addEventListener('input', () => { cfg.falsePrompt = falsePromptInput.value; });

                    function updateBooleanPrompts() {
                        const showTrue = cfg.trueAction === 'ai';
                        const showFalse = cfg.falseAction === 'ai';
                        const anyAI = showTrue || showFalse;
                        if (anyAI) {
                            aiCheckbox.checked = true;
                            cfg.aiEnabled = true;
                            aiSettingsDiv.style.display = 'block';
                            aiCheckbox.disabled = true;
                        } else {
                            aiCheckbox.disabled = false;
                        }
                        generalPromptGroup.style.display = anyAI ? 'none' : '';
                        booleanPromptsContainer.style.display = anyAI ? 'block' : 'none';
                        booleanPromptsContainer.querySelector('[data-prompt-type="true"]').style.display = showTrue ? '' : 'none';
                        booleanPromptsContainer.querySelector('[data-prompt-type="false"]').style.display = showFalse ? '' : 'none';
                    }
                    updateBooleanPrompts();
                } else if (cfg.manualSubType === 'choice') {
                    const choiceDiv = document.createElement('div');
                    choiceDiv.className = 'choice-fields';
                    const currentChoiceType = cfg.choiceType;
                    if (currentChoiceType === 'multiple') { if (!cfg.choiceDefaultIndexes) cfg.choiceDefaultIndexes = []; }
                    else { if (cfg.choiceDefaultIndex === undefined) cfg.choiceDefaultIndex = 0; }
                    const optionsContainer = document.createElement('div');
                    optionsContainer.className = 'choice-options-list';
                    function renderOptions() {
                        optionsContainer.innerHTML = '';
                        cfg.choiceOptions.forEach((opt, idx) => {
                            const row = document.createElement('div');
                            row.className = 'choice-option-row';
                            let selectInput;
                            if (currentChoiceType === 'multiple') {
                                selectInput = document.createElement('input');
                                selectInput.type = 'checkbox';
                                selectInput.checked = cfg.choiceDefaultIndexes.includes(idx);
                                selectInput.addEventListener('change', () => {
                                    if (selectInput.checked) { if (!cfg.choiceDefaultIndexes.includes(idx)) cfg.choiceDefaultIndexes.push(idx); }
                                    else { cfg.choiceDefaultIndexes = cfg.choiceDefaultIndexes.filter(i => i !== idx); }
                                });
                            } else {
                                selectInput = document.createElement('input');
                                selectInput.type = 'radio';
                                selectInput.name = `choice-default-${tag}`;
                                selectInput.checked = (cfg.choiceDefaultIndex === idx);
                                selectInput.addEventListener('change', () => { cfg.choiceDefaultIndex = idx; });
                            }
                            const input = document.createElement('input');
                            input.type = 'text';
                            input.value = opt;
                            input.placeholder = `选项 ${idx + 1}`;
                            input.style.flex = '1';
                            input.style.maxWidth = '200px';
                            input.addEventListener('input', (e) => { cfg.choiceOptions[idx] = e.target.value; });
                            const deleteBtn = document.createElement('button');
                            deleteBtn.className = 'icon-btn small';
                            deleteBtn.innerHTML = `<svg viewBox="0 0 24 24" width="12" height="12"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>`;
                            deleteBtn.style.color = '#FF3B30';
                            deleteBtn.style.marginLeft = '4px';
                            deleteBtn.onclick = () => {
                                cfg.choiceOptions.splice(idx, 1);
                                if (currentChoiceType === 'multiple') {
                                    cfg.choiceDefaultIndexes = cfg.choiceDefaultIndexes.filter(i => i !== idx).map(i => i > idx ? i - 1 : i);
                                } else {
                                    if (cfg.choiceDefaultIndex >= cfg.choiceOptions.length) cfg.choiceDefaultIndex = cfg.choiceOptions.length - 1;
                                    else if (cfg.choiceDefaultIndex > idx) cfg.choiceDefaultIndex--;
                                }
                                renderOptions();
                            };
                            if (cfg.choiceOptions.length <= 2) { deleteBtn.disabled = true; deleteBtn.style.opacity = '0.3'; }
                            row.appendChild(selectInput);
                            row.appendChild(input);
                            row.appendChild(deleteBtn);
                            optionsContainer.appendChild(row);
                        });
                        const addBtn = document.createElement('button');
                        addBtn.className = 'add-option-btn';
                        addBtn.textContent = '+ 添加选项';
                        addBtn.onclick = () => { cfg.choiceOptions.push('新选项'); renderOptions(); };
                        optionsContainer.appendChild(addBtn);
                    }
                    renderOptions();
                    choiceDiv.appendChild(optionsContainer);
                    manualOptionsContainer.appendChild(choiceDiv);
                } else if (cfg.manualSubType === 'text') {
                    const textGroup = document.createElement('div');
                    textGroup.className = 'input-group';
                    const displayLabel = document.createElement('label');
                    displayLabel.textContent = '显示文本';
                    const displayInput = document.createElement('input');
                    displayInput.type = 'text';
                    displayInput.className = 'display-text-input';
                    displayInput.placeholder = '输入框中的灰色提示文字';
                    displayInput.value = cfg.displayText || '';
                    displayInput.addEventListener('input', () => { cfg.displayText = displayInput.value; });
                    textGroup.appendChild(displayLabel);
                    textGroup.appendChild(displayInput);
                    manualOptionsContainer.appendChild(textGroup);
                } else if (cfg.manualSubType === 'image') {
                    const hint = document.createElement('div');
                    hint.style.fontSize = '12px';
                    hint.style.color = 'var(--text-sub)';
                    hint.textContent = '支持剪贴板导入和本地添加，可填写题注和简介';
                    manualOptionsContainer.appendChild(hint);

                    const captionSwitchContainer = document.createElement('div');
                    captionSwitchContainer.style.display = 'flex';
                    captionSwitchContainer.style.alignItems = 'center';
                    captionSwitchContainer.style.gap = '4px';
                    captionSwitchContainer.style.marginTop = '8px';
                    const captionLabel = document.createElement('label');
                    captionLabel.textContent = '生成图注';
                    const captionSwitchEl = document.createElement('label');
                    captionSwitchEl.className = 'switch';
                    const captionCheckbox = document.createElement('input');
                    captionCheckbox.type = 'checkbox';
                    captionCheckbox.checked = cfg.generateCaption;
                    captionCheckbox.addEventListener('change', () => { cfg.generateCaption = captionCheckbox.checked; });
                    const captionSlider = document.createElement('span');
                    captionSlider.className = 'slider round';
                    captionSwitchEl.appendChild(captionCheckbox);
                    captionSwitchEl.appendChild(captionSlider);
                    captionSwitchContainer.appendChild(captionLabel);
                    captionSwitchContainer.appendChild(captionSwitchEl);
                    manualOptionsContainer.appendChild(captionSwitchContainer);
                }
            }

            renderManualSubUI();

            inputTypeSelect.addEventListener('change', () => {
                cfg.inputType = inputTypeSelect.value;
                const showManual = cfg.inputType === 'manual';
                const isFixed = cfg.inputType === 'fixed';
                typeLabel.style.display = showManual ? '' : 'none';
                manualTypeSelect.style.display = showManual ? '' : 'none';
                const showChoiceType = showManual && manualTypeSelect.value === 'choice';
                choiceTypeLabel.style.display = showChoiceType ? '' : 'none';
                choiceTypeSelect.style.display = showChoiceType ? '' : 'none';
                if (isFixed) {
                    cfg.aiEnabled = false;
                    aiCheckbox.checked = false;
                    aiSettingsDiv.style.display = 'none';
                }
                aiSectionTitle.style.display = isFixed ? 'none' : 'flex';
                aiSubContainer.style.display = isFixed ? 'none' : '';
                autoInputGroup.style.display = (cfg.inputType === 'none' && !cfg.aiEnabled) ? '' : 'none';
                renderManualSubUI();
            });
            manualTypeSelect.addEventListener('change', () => {
                cfg.manualSubType = manualTypeSelect.value;
                const showChoiceType = cfg.inputType === 'manual' && manualTypeSelect.value === 'choice';
                choiceTypeLabel.style.display = showChoiceType ? '' : 'none';
                choiceTypeSelect.style.display = showChoiceType ? '' : 'none';
                renderManualSubUI();
            });
            choiceTypeSelect.addEventListener('change', () => {
                cfg.choiceType = choiceTypeSelect.value;
                if (cfg.choiceType === 'multiple') cfg.choiceDefaultIndexes = [];
                else cfg.choiceDefaultIndex = 0;
                renderManualSubUI();
            });
            aiCheckbox.addEventListener('change', () => {
                cfg.aiEnabled = aiCheckbox.checked;
                aiSettingsDiv.style.display = cfg.aiEnabled ? 'block' : 'none';
                autoInputGroup.style.display = (cfg.inputType === 'none' && !cfg.aiEnabled) ? '' : 'none';
            });
            thinkCheckbox.addEventListener('change', () => { cfg.thinkingMode = thinkCheckbox.checked; });

            itemDiv.appendChild(headerDiv);
            itemDiv.appendChild(bodyDiv);
            listContainer.appendChild(itemDiv);
        });
    } catch (error) {
        console.error("Word 抓取控件异常:", error);
        emptyState.style.display = 'block';
        listContainer.style.display = 'none';
        updateClearButtonState(false);
    } finally {
        isWordRefreshing = false;
    }
}

async function writeWordCustomData(template, aiData) {
    return Word.run(async (context) => {
        const contentControls = context.document.contentControls;
        contentControls.load("items/tag, items/title");
        await context.sync();
        const config = template.controlsConfig || {};
        let writeCount = 0;

        for (const [tag, cfg] of Object.entries(config)) {
            if (cfg.inputType === 'fixed') {
                const fixedText = resolveFixedConfigValue(cfg);
                if (fixedText && fixedText.trim()) {
                    const targetControls = contentControls.items.filter(c => c.tag === tag || c.title === tag);
                    for (const control of targetControls) {
                        control.insertText(fixedText, "Replace");
                        control.font.size = 12;
                        control.font.name = "宋体";
                        writeCount++;
                    }
                }
                continue;
            }
            if (cfg.manualSubType === 'boolean' && cfg.inputType === 'manual') {
                const booleanValue = aiData[tag];
                const realValue = (booleanValue === 'true');
                const falseAction = cfg.falseAction;
                const trueAction = cfg.trueAction;
                let finalText = '';
                if (realValue && trueAction === 'fixed') finalText = cfg.trueActionFixedText || '';
                else if (realValue && trueAction === 'ai') finalText = aiData[tag] || '';
                else if (!realValue && falseAction === 'fixed') finalText = cfg.falseActionFixedText || '';
                else if (!realValue && falseAction === 'ai') finalText = aiData[tag] || '';
                if (finalText.trim()) {
                    const targetControls = contentControls.items.filter(c => c.tag === tag || c.title === tag);
                    for (const control of targetControls) {
                        control.insertText(finalText, "Replace");
                        control.font.size = 12;
                        control.font.name = "宋体";
                        writeCount++;
                    }
                }
                continue;
            }

            if (cfg.manualSubType === 'image' && cfg.inputType === 'manual') {
                const images = cfg.images || [];
                const hasAI = cfg.aiEnabled;
                const prompt = cfg.aiPrompt;
                const genCaption = cfg.generateCaption;
                const targetControls = contentControls.items.filter(c => c.tag === tag || c.title === tag);
                for (const control of targetControls) {
                    if (!hasAI) {
                        for (const img of images) {
                            const pureBase64 = img.base64.split(',')[1];
                            control.insertInlinePictureFromBase64(pureBase64, "End");
                        }
                    } else if (hasAI && !prompt && genCaption) {
                        const captionText = aiData[tag] || '';
                        for (const img of images) {
                            const pureBase64 = img.base64.split(',')[1];
                            control.insertInlinePictureFromBase64(pureBase64, "End");
                            if (captionText) control.insertText(`\n图注：${captionText}`, "End");
                        }
                    } else if (hasAI && prompt) {
                        const text = aiData[tag] || '';
                        if (text.trim()) control.insertText(text, "Replace");
                    }
                    writeCount++;
                }
                continue;
            }

            let finalText = '';
            if (cfg.aiEnabled && aiData[tag] && aiData[tag].trim()) finalText = aiData[tag];
            else if (cfg.autoInputText && cfg.autoInputText.trim()) finalText = cfg.autoInputText;
            else if (aiData[tag] && aiData[tag].trim()) finalText = aiData[tag];
            if (cfg.aiEnabled && cfg.wordCount && Number(cfg.wordCount) > 0 && finalText) {
                finalText = applyWordLimit(finalText, Number(cfg.wordCount));
            }

            if (!finalText.trim()) continue;

            const targetControls = contentControls.items.filter(c => c.tag === tag || c.title === tag);
            for (const control of targetControls) {
                control.insertText(finalText, "Replace");
                control.font.size = 12;
                control.font.name = "宋体";
                writeCount++;
            }
        }
        await context.sync();
        if (writeCount === 0) {
            const body = context.document.body;
            let insertText = '';
            for (const [tag, cfg] of Object.entries(config)) {
                let finalText = '';
                if (cfg.aiEnabled && aiData[tag] && aiData[tag].trim()) finalText = aiData[tag];
                else if (cfg.autoInputText && cfg.autoInputText.trim()) finalText = cfg.autoInputText;
                else if (aiData[tag] && aiData[tag].trim()) finalText = aiData[tag];
                if (finalText.trim()) insertText += `${tag}：\n${finalText}\n\n`;
            }
            if (insertText.trim()) body.insertText(insertText.trim(), Word.InsertLocation.end);
        }
        await context.sync();
    });
}