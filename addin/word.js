// ========== Word 状态与辅助 ==========
var currentTopicCount = 3;
var generatedTopics = [];
var ITEM_HEIGHT = 43;

function getTimetableData() {
    var ttClasses = new Set();
    var ttCourses = new Set();
    var courseToClasses = {};

    for (var d = 0; d < 5; d++) {
        if (CONFIG.timetable && CONFIG.timetable[d]) {
            CONFIG.timetable[d].forEach(function (cell) {
                var crs = cell.course ? cell.course.trim() : "";
                var cls = cell.classStr ? cell.classStr.trim() : "";
                if (crs) ttCourses.add(crs);
                if (cls) ttClasses.add(cls);
                if (crs && cls) {
                    if (!courseToClasses[crs]) courseToClasses[crs] = new Set();
                    courseToClasses[crs].add(cls);
                }
            });
        }
    }
    return { classes: Array.from(ttClasses), courses: Array.from(ttCourses), courseMap: courseToClasses };
}

function autoSelectClassForCourse(courseName) {
    var classInput = document.getElementById("class-input-val");
    if (!classInput) return;
    var ttData = getTimetableData();
    var classesForCourse = ttData.courseMap[courseName];
    if (classesForCourse && classesForCourse.size > 0) {
        var classArr = Array.from(classesForCourse);
        var randomClass = classArr[Math.floor(Math.random() * classArr.length)];
        classInput.value = randomClass;
    }
}

function renderCourseDropdown() {
    var dropdown = document.getElementById("course-select-dropdown");
    var input = document.getElementById("course");
    if (!dropdown || !input) return;

    dropdown.innerHTML = "";
    var ttData = getTimetableData();
    if (!Array.isArray(CONFIG.courses)) CONFIG.courses = [];

    var seen = {};
    var courseList = [];
    ttData.courses.forEach(function (c) {
        var name = String(c || "").trim();
        if (!name || seen[name]) return;
        seen[name] = true;
        courseList.push({ name: name, fromTimetable: true });
    });
    CONFIG.courses.forEach(function (c) {
        var name = String(c || "").trim();
        if (!name || seen[name]) return;
        seen[name] = true;
        courseList.push({ name: name, fromTimetable: false });
    });

    courseList.forEach(function (item) {
        var opt = document.createElement("div");
        opt.className = "custom-select-item";
        opt.innerHTML = item.fromTimetable
            ? "<span>" + item.name + " <span style='font-size:12px;color:var(--text-sub)'>(课表)</span></span>"
            : "<span>" + item.name + "</span>";
        opt.onclick = function () {
            input.value = item.name;
            dropdown.style.display = "none";
            var disp = document.getElementById("course-select-display");
            if (disp) disp.classList.remove("active");
            autoSelectClassForCourse(item.name);
        };
        dropdown.appendChild(opt);
    });
}

function renderClassDropdown() {
    var dropdown = document.getElementById("class-select-dropdown");
    var input = document.getElementById("class-input-val");
    if (!dropdown || !input) return;

    dropdown.innerHTML = "";
    var ttData = getTimetableData();
    if (!Array.isArray(CONFIG.classes)) CONFIG.classes = [];

    var seen = {};
    var classList = [];
    ttData.classes.forEach(function (c) {
        var name = String(c || "").trim();
        if (!name || seen[name]) return;
        seen[name] = true;
        classList.push({ name: name, fromTimetable: true });
    });
    CONFIG.classes.forEach(function (c) {
        var name = String(c || "").trim();
        if (!name || seen[name]) return;
        seen[name] = true;
        classList.push({ name: name, fromTimetable: false });
    });

    classList.forEach(function (item) {
        var opt = document.createElement("div");
        opt.className = "custom-select-item";
        opt.innerHTML = item.fromTimetable
            ? "<span>" + item.name + " <span style='font-size:12px;color:var(--text-sub)'>(课表)</span></span>"
            : "<span>" + item.name + "</span>";
        opt.onclick = function () {
            input.value = item.name;
            dropdown.style.display = "none";
            var disp = document.getElementById("class-select-display");
            if (disp) disp.classList.remove("active");
        };
        dropdown.appendChild(opt);
    });
}

// ========== AI 课题拆解与外链搜图 ==========
async function fetchAndRenderTopics(targetCount, isDragging) {
    var topicInput = document.getElementById("topic");
    var courseInput = document.getElementById("course");
    var courseVal = courseInput ? courseInput.value : "";
    var panel = document.getElementById("ai-topic-panel");
    var list = document.getElementById("topic-list");
    var aiBtn = document.getElementById("ai-topic-btn");

    if (!CONFIG.url) {
        var desktopBtn = document.getElementById("nav-desktop");
        if (desktopBtn) {
            desktopBtn.classList.add("error-flash");
            setTimeout(function () { desktopBtn.classList.remove("error-flash"); }, 400);
        }
        showStatus("请先在桌面端 SchemaAI 的「设置」中配置接口", "error");
        return;
    }

    currentTopicCount = targetCount;
    if (panel) panel.style.display = "block";
    if (aiBtn) aiBtn.classList.add("disabled");
    if (list) {
        list.style.height = (targetCount * ITEM_HEIGHT) + "px";
        list.innerHTML = "<div class='thinking-center'>处理中...</div>";
    }

    try {
        var prompt = `课程：${courseVal}。大类：${topicInput ? topicInput.value : ""}。请拆分为恰好 ${targetCount} 个循序渐进的课时标题。要求：每个标题是简洁的单一课题名称（12 字以内），不得包含冒号、破折号、括号、副标题或解释性文字，例如只输出“光源类型与基础参数”，不要“打光设备入门：光源类型与基础参数”。请仅输出纯 JSON 格式：{"topics": ["课题1", "课题2", ...]}`;

        // 统一经桌面端转发（Office WebView2 直接跨域请求会被 CORS 拦截）
        var resJson = await requestAIChat({
            model: CONFIG.model,
            messages: [{ role: "user", content: prompt }],
            temperature: 0.5
        });

        var rawText = (resJson.choices && resJson.choices[0] && resJson.choices[0].message)
            ? (resJson.choices[0].message.content || resJson.choices[0].message.reasoning_content || "")
            : "";

        rawText = rawText.replace(/<think>[\s\S]*?<\/think>/g, "").trim();
        rawText = rawText.replace(/\x60{3}json|\x60{3}/gi, "").trim();

        var startIndex = rawText.indexOf("{");
        var endIndex = rawText.lastIndexOf("}");
        if (startIndex !== -1 && endIndex !== -1 && endIndex > startIndex) {
            rawText = rawText.substring(startIndex, endIndex + 1);
            var obj = JSON.parse(rawText);
            generatedTopics = obj.topics || obj.items || obj.courses || Object.values(obj).find(Array.isArray) || [];
        } else {
            var arrMatch = rawText.match(/\[([\s\S]*)\]/);
            if (arrMatch) {
                generatedTopics = JSON.parse("[" + arrMatch[1] + "]");
            } else {
                throw new Error("未能解析出有效课题数组");
            }
        }

        generatedTopics = (Array.isArray(generatedTopics) ? generatedTopics : [])
            .map(cleanTopicTitle)
            .filter(function (title) { return title !== ""; });
        if (!Array.isArray(generatedTopics) || generatedTopics.length === 0) throw new Error("课题列表为空");

        if (list) {
            list.innerHTML = "";
            generatedTopics.forEach(function (text, index) {
                var item = document.createElement("div");
                item.className = "topic-item placeholder";
                var cleanText = String(text).replace(/\*\*/g, "").replace(/\*/g, "").trim();

                setTimeout(function () {
                    item.className = "topic-item slide-in selected";
                    if (index > 0) item.classList.remove("selected");
                    item.style.animationDelay = (index * 0.05) + "s";

                    // 选中项右侧展示深绿色跳转图标，点击直接搜必应图片
                    item.innerHTML = "<span class='topic-text-span' style='flex:1; pointer-events:none;'>" + cleanText + "</span>" +
                        "<button class='topic-search-btn' title='搜图片辅料' style='padding:4px; margin-left:8px; z-index:2; background:none; border:none; cursor:pointer;'><svg viewBox='0 0 24 24' width='16' height='16' stroke='#059669' stroke-width='2' fill='none' stroke-linecap='round' stroke-linejoin='round'><path d='M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6'></path><polyline points='15 3 21 3 21 9'></polyline><line x1='10' y1='14' x2='21' y2='3'></line></svg></button>";

                    var searchBtn = item.querySelector('.topic-search-btn');
                    if (searchBtn) {
                        searchBtn.onclick = function (e) {
                            e.stopPropagation();
                            var query = encodeURIComponent(cleanText);
                            window.open("https://www.bing.com/images/search?q=" + query, "_blank");
                        };
                    }
                }, 50);

                item.onclick = function () {
                    document.querySelectorAll(".topic-item").forEach(function (el) { el.classList.remove("selected"); });
                    item.classList.add("selected");
                };
                list.appendChild(item);
            });
            setTimeout(function () { list.style.height = "auto"; }, 300);
        }
    } catch (error) {
        var errMsg = error.message || error.toString() || "未知错误";
        if (list) list.innerHTML = "<div class='thinking-center' style='color:var(--error-color); padding:0 12px; text-align:center;'>失败: " + errMsg + "</div>";
    } finally {
        if (aiBtn) aiBtn.classList.remove("disabled");
    }
}

function initDragToLoad() {
    var handle = document.getElementById("drag-handle");
    var list = document.getElementById("topic-list");
    if (!handle || !list) return;

    var isDragging = false, startY = 0, initialCount = 3;
    handle.addEventListener("mousedown", function (e) {
        if (generatedTopics.length === 0) return;
        isDragging = true;
        startY = e.clientY;
        initialCount = currentTopicCount;
        document.body.style.cursor = "ns-resize";
        list.style.height = (initialCount * ITEM_HEIGHT) + "px";
    });
    document.addEventListener("mousemove", function (e) {
        if (!isDragging) return;
        var deltaY = e.clientY - startY;
        var newCount = Math.max(1, initialCount + Math.round(deltaY / ITEM_HEIGHT));
        newCount = Math.min(newCount, 15);
        if (newCount !== currentTopicCount) {
            currentTopicCount = newCount;
            list.style.height = (currentTopicCount * ITEM_HEIGHT) + "px";
            var mixedData = [];
            for (var i = 0; i < currentTopicCount; i++) {
                mixedData.push(i < generatedTopics.length ? generatedTopics[i] : "");
            }
            renderDragSlots(mixedData);
        }
    });
    document.addEventListener("mouseup", function () {
        if (!isDragging) return;
        isDragging = false;
        document.body.style.cursor = "default";
        if (currentTopicCount !== generatedTopics.length) fetchAndRenderTopics(currentTopicCount, true);
        else {
            list.innerHTML = "";
            generatedTopics.forEach(function (text, index) {
                var item = document.createElement("div");
                item.className = "topic-item";
                if (index === 0) item.classList.add("selected");
                var cleanText = String(text).replace(/\*\*/g, "").replace(/\*/g, "").trim();

                item.innerHTML = "<span class='topic-text-span' style='flex:1; pointer-events:none;'>" + cleanText + "</span>" +
                    "<button class='topic-search-btn' title='搜图片辅料' style='padding:4px; margin-left:8px; z-index:2; background:none; border:none; cursor:pointer;'><svg viewBox='0 0 24 24' width='16' height='16' stroke='#059669' stroke-width='2' fill='none' stroke-linecap='round' stroke-linejoin='round'><path d='M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6'></path><polyline points='15 3 21 3 21 9'></polyline><line x1='10' y1='14' x2='21' y2='3'></line></svg></button>";

                var searchBtn = item.querySelector('.topic-search-btn');
                if (searchBtn) {
                    searchBtn.onclick = function (e) {
                        e.stopPropagation();
                        var query = encodeURIComponent(cleanText);
                        window.open("https://www.bing.com/images/search?q=" + query, "_blank");
                    };
                }

                item.onclick = function () {
                    document.querySelectorAll(".topic-item").forEach(function (el) { el.classList.remove("selected"); });
                    item.classList.add("selected");
                };
                list.appendChild(item);
            });
            list.style.height = "auto";
        }
    });
}

function renderDragSlots(topicsArray) {
    var list = document.getElementById("topic-list");
    if (!list) return;
    list.innerHTML = "";
    topicsArray.forEach(function (text, index) {
        var item = document.createElement("div");
        item.className = "topic-item placeholder";
        if (index < generatedTopics.length) {
            item.innerText = text;
            item.style.color = "var(--text-main)";
            item.style.justifyContent = "flex-start";
        } else if (index === currentTopicCount - 1 && currentTopicCount > generatedTopics.length) {
            item.innerText = "生成 " + currentTopicCount + " 课时";
            item.style.fontWeight = "bold";
            item.style.color = "var(--text-main)";
            item.style.justifyContent = "center";
        } else {
            item.innerText = "";
        }
        list.appendChild(item);
    });
}

// ========== 图片辅助交互 ==========
function openImageDescModal(id) {
    var img = uploadedImages.find(function (i) { return i.id === id; });
    if (!img) return;
    var idEl = document.getElementById("current-img-id");
    var descEl = document.getElementById("current-img-desc");
    if (idEl) idEl.value = id;
    if (descEl) descEl.value = img.desc || "";
    var overlay = document.getElementById("modal-overlay");
    var modal = document.getElementById("img-desc-modal");
    if (overlay) overlay.classList.add("open");
    if (modal) modal.classList.add("open");
}

function renderImageGallery() {
    var gallery = document.getElementById("image-gallery");
    if (!gallery) return;
    gallery.innerHTML = "";
    uploadedImages.forEach(function (img) {
        var div = document.createElement("div");
        div.className = "image-item";
        div.onclick = function () { openImageDescModal(img.id); };
        var descHtml = img.desc ? "<div class='img-has-desc' title='已添加简述'></div>" : "";
        div.innerHTML = "<img src='" + img.base64 + "' class='img-preview' title='" + (img.desc || "点击添加图片描述") + "'>" +
            descHtml +
            "<div class='img-delete' data-id='" + img.id + "'><svg viewBox='0 0 24 24'><line x1='18' y1='6' x2='6' y2='18'></line><line x1='6' y1='6' x2='18' y2='18'></line></svg></div>";
        gallery.appendChild(div);
    });
    document.querySelectorAll(".img-delete").forEach(function (btn) {
        btn.onclick = function (e) {
            e.stopPropagation();
            var targetId = e.currentTarget.getAttribute("data-id");
            uploadedImages = uploadedImages.filter(function (i) { return i.id !== targetId; });
            renderImageGallery();
        };
    });
}

// ========== 自动配图 / 批量写入辅助 ==========

// 清理 AI 生成的课题标题：去掉副标题、冒号、破折号、括号与编号，只保留简洁的主标题
function cleanTopicTitle(raw) {
    var text = String(raw == null ? "" : raw).replace(/\*\*/g, "").replace(/\*/g, "").trim();
    text = text.split(/[：:]/)[0];
    text = text.split(/[—–]{1,2}/)[0];
    text = text.replace(/（[^）]*）|\([^)]*\)/g, "");
    text = text.replace(/^\s*\d+\s*[\.．、]\s*/, "");
    text = text.replace(/^[\s\-–—]+|[\s\-–—]+$/g, "");
    return text.trim();
}

// 从桌面端搜索相关配图（返回可直接用于插入的图片数组）
async function searchAutoImages(query, count) {
    if (!window.SchemaConfig || typeof window.SchemaConfig.searchImages !== "function") return [];
    try {
        var res = await window.SchemaConfig.searchImages(query, count || 2);
        if (!res || !res.ok || !Array.isArray(res.images)) return [];
        return res.images.map(function (item, index) {
            return {
                id: "AUTOIMG_" + (index + 1) + "_" + Date.now().toString(36),
                base64: item.dataUrl,
                link: item.sourceUrl || "",
                title: item.title || "",
                desc: ""
            };
        });
    } catch (error) {
        return [];
    }
}

// 根据 AI 给出的 image_queries 搜索配图，并使用 AI 生成图注
async function searchImagesForLesson(aiData, fallbackTopic) {
    var specs = [];
    var queries = (aiData && Array.isArray(aiData.image_queries)) ? aiData.image_queries : [];
    queries.forEach(function (item) {
        if (!item) return;
        var query = "";
        var caption = "";
        if (typeof item === "string") {
            query = item;
        } else {
            query = item.query || item.q || "";
            caption = item.caption || item.desc || "";
        }
        query = String(query).trim();
        if (!query) return;
        caption = String(caption).trim();
        if (!caption || caption === "相关示意图") {
            caption = fallbackTopic ? (fallbackTopic + "示意图") : "教学配图";
        }
        specs.push({ query: query, caption: caption });
    });

    if (specs.length === 0) {
        specs.push({
            query: fallbackTopic ? (fallbackTopic + " 结构 示意图") : "教学 结构 示意图",
            caption: fallbackTopic ? (fallbackTopic + "示意图") : "教学配图"
        });
    }
    specs = specs.slice(0, 2);

    var images = [];
    for (var i = 0; i < specs.length; i++) {
        var found = await searchAutoImages(specs[i].query, 1);
        if (found.length > 0) {
            var img = found[0];
            img.desc = specs[i].caption;
            img.query = specs[i].query;
            images.push(img);
        }
    }
    if (images.length === 0) {
        var fallback = await searchAutoImages((fallbackTopic || "教学") + " 结构 示意图", 2);
        fallback.forEach(function (img, index) {
            if (index < 2) {
                img.desc = fallbackTopic ? (fallbackTopic + "示意图") : "教学配图";
                images.push(img);
            }
        });
    }
    return images;
}

// 将候选图片重新交给 AI 审核：剔除与章节内容无关的图片，并采用 AI 修订后的图注
async function verifyImagesWithAI(formData, aiData, images) {
    if (!images || images.length === 0) return [];
    try {
        var summaryParts = [];
        if (aiData && aiData.objectives) summaryParts.push(aiData.objectives);
        if (aiData && aiData.process_new) summaryParts.push(aiData.process_new);
        var summary = summaryParts.join("\n").replace(/\s+/g, " ").substring(0, 700);
        var prompt = "你是教材配图审核员。课程：" + (formData.course || "") +
            "，课题：" + (formData.topic || "") + "。\n章节内容摘要：" + summary +
            "\n候选图片共 " + images.length + " 张。请挑选与本章节内容最相关、最适合作为教材配图的 1 张（最多 1 张）。" +
            "允许结构示意图、原理图、实物照片、拆装照片；剔除与课题无关的图片（人物、风景、广告、无关物品等）。" +
            "请仅输出 JSON：{\"results\":[{\"index\":0,\"relevant\":true,\"caption\":\"20字以内、准确描述图片内容的图注\"}]}";
        var content = [{ type: "text", text: prompt }];
        images.forEach(function (img) {
            if (img.base64) content.push({ type: "image_url", image_url: { url: img.base64 } });
        });
        var jsonRes = await requestAIChat({
            messages: [{ role: "user", content: content }],
            max_tokens: 900,
            temperature: 0.1,
            timeoutSecs: 35
        });
        var raw = "";
        var choice = jsonRes.choices && jsonRes.choices[0];
        if (choice && choice.message) {
            raw = choice.message.content || choice.message.reasoning_content || "";
        }
        raw = String(raw).replace(/<think>[\s\S]*?<\/think>/g, "").trim();
        raw = raw.replace(/\x60{3}(?:json)?|\x60{3}/gi, "").trim();
        var start = raw.indexOf("{");
        var end = raw.lastIndexOf("}");
        if (start !== -1 && end !== -1 && end > start) raw = raw.substring(start, end + 1);
        var parsed = JSON.parse(raw);
        var results = parsed.results || parsed.images || parsed.data || [];
        var approved = [];
        images.forEach(function (img, index) {
            var hit = null;
            results.forEach(function (item) {
                if (!item) return;
                if (String(item.index) === String(index)) hit = item;
            });
            if (!hit && results[index]) hit = results[index];
            if (!hit) { approved.push(img); return; }
            var relevant = hit.relevant !== false && String(hit.relevant) !== "false" && hit.keep !== false;
            if (!relevant) return;
            var caption = String(hit.caption || "").trim();
            if (caption && caption !== "相关示意图") img.desc = caption;
            approved.push(img);
        });
        if (approved.length === 0) console.warn("AI 审核后没有可用配图，本次不插入图片");
        return approved;
    } catch (error) {
        console.warn("配图 AI 审核失败，保留候选图片", error);
        return images;
    }
}

// 去重：同一张图片（base64 尾部或图片链接相同）只保留一张
function dedupeImages(images) {
    var seen = {};
    return (images || []).filter(function (img) {
        if (!img) return false;
        var key = "";
        if (img.base64 && img.base64.length > 80) key = img.base64.slice(-120);
        if (!key) key = img.link || "";
        if (!key) key = String(img.id || Math.random());
        if (seen[key]) return false;
        seen[key] = true;
        return true;
    });
}

// 搜索 + AI 审核；每篇教案最多配 1 张图，且避免重复/连续两张
async function searchAndVerifyImages(formData, aiData, topic) {
    var images = dedupeImages(await searchImagesForLesson(aiData, topic));
    if (images.length === 0) return [];
    var approved = dedupeImages(await verifyImagesWithAI(formData, aiData, images));
    if (approved.length === 0) {
        try {
            var extra = await searchAutoImages(topic + " 结构图 原理图 简图", 2);
            extra.forEach(function (img) { img.desc = topic + "示意图"; });
            extra = dedupeImages(extra);
            if (extra.length > 0) {
                approved = dedupeImages(await verifyImagesWithAI(formData, aiData, extra));
            }
        } catch (extraError) {
            console.warn("补充搜图失败", extraError);
        }
    }
    return approved.slice(0, 2);
}

// 收集本次批量写入的课题（AI 拆题结果优先，否则使用当前输入/选中项）
function collectBatchTopics() {
    var list = [];
    var seen = {};
    (generatedTopics || []).forEach(function (topic) {
        var text = cleanTopicTitle(topic);
        if (text && !seen[text]) {
            seen[text] = true;
            list.push(text);
        }
    });
    if (list.length === 0) {
        var selectedItem = document.querySelector(".topic-item.selected");
        var span = selectedItem ? selectedItem.querySelector(".topic-text-span") : null;
        var topicEl = document.getElementById("topic");
        var fallback = span ? span.innerText.trim() : (topicEl ? topicEl.value.trim() : "");
        if (fallback) list.push(fallback);
    }
    return list;
}

function currentWordFormData(topic) {
    var courseEl = document.getElementById("course");
    var classEl = document.getElementById("class-input-val");
    var typeRadio = document.querySelector('input[name="courseType"]:checked');
    var contentEl = document.getElementById("content");
    var needPostscriptEl = document.getElementById("need-postscript");
    var now = new Date();
    return {
        teacher: CONFIG.teacher,
        major: CONFIG.major,
        classStr: classEl ? classEl.value.trim() : "",
        course: courseEl ? courseEl.value.trim() : "",
        topic: topic || "",
        courseType: typeRadio ? typeRadio.value : "理论课",
        contentInfo: contentEl ? (contentEl.value || "无") : "无",
        needPostscript: needPostscriptEl ? needPostscriptEl.checked : true,
        date: now.getFullYear() + "年" + String(now.getMonth() + 1).padStart(2, '0') + "月" + String(now.getDate()).padStart(2, '0') + "日"
    };
}

// 在文档末尾追加一个课题的完整教案章节（批量写入的后续课题使用）
async function appendLessonSection(formData, aiData, images) {
    var imgs = images || [];
    await Word.run(async (context) => {
        var body = context.document.body;
        var sep = body.insertParagraph("————————————————————————", "End");
        sep.font.color = "#C7C7CC";
        sep.font.size = 10.5;

        var title = body.insertParagraph("课题：" + formData.topic, "End");
        title.font.name = "宋体";
        title.font.size = 16;
        title.font.bold = true;
        title.font.color = "#1C1C1E";

        function addField(label, value) {
            if (!value || String(value).trim() === "") return;
            var heading = body.insertParagraph(label, "End");
            heading.font.name = "宋体";
            heading.font.size = 12;
            heading.font.bold = true;
            heading.font.color = "#1C1C1E";
            String(value).split("\n").forEach(function (line) {
                if (line.trim() === "") return;
                var paragraph = body.insertParagraph(line.trim(), "End");
                paragraph.font.name = "宋体";
                paragraph.font.size = 12;
                paragraph.font.color = "#1C1C1E";
                paragraph.font.spacing = 1;
            });
        }

        addField("教学目的", aiData.objectives);
        if (aiData.practical_content || aiData.practical_equipment) {
            addField("实训内容", aiData.practical_content);
            addField("实训设备", aiData.practical_equipment);
        }
        addField("教学重点", aiData.focus);
        addField("教学难点", aiData.difficulties);
        addField("教学辅助", aiData.aids);
        addField("组织教学", aiData.process_org);
        addField("讲授新课", aiData.process_new);
        addField("归纳小结", aiData.process_summary);
        addField("课后作业", aiData.process_hw);
        addField("教学后记", aiData.postscript);

        if (imgs.length > 0) {
            var imageHeading = body.insertParagraph("配图", "End");
            imageHeading.font.name = "宋体";
            imageHeading.font.size = 12;
            imageHeading.font.bold = true;
            imgs.forEach(function (img, index) {
                try {
                    var pureBase64 = img.base64.split(",")[1];
                    body.insertParagraph("", "End");
                    var pic = body.insertInlinePictureFromBase64(pureBase64, "End");
                    pic.lockAspectRatio = true;
                    pic.width = 220;
                    try { pic.getRange().paragraphAlignment = "centered"; } catch (e) { /* 忽略 */ }
                    var caption = body.insertParagraph("图" + (index + 1) + "  " + (img.desc || ""), "End");
                    caption.alignment = "centered";
                    caption.font.name = "宋体";
                    caption.font.size = 10.5;
                    caption.font.color = "#8E8E93";
                } catch (imageError) { /* 单张图片失败不影响整体 */ }
            });
        }
        await context.sync();
    });
}

// 文档末尾追加“配图”章节（自动搜索的图片未被 AI 在正文引用时使用）
// 规整 AI 返回字段，避免 undefined
function normalizeLessonFields(aiData) {
    [
        "objectives", "process_org", "process_new", "focus", "difficulties",
        "aids", "process_summary", "process_hw", "postscript",
        "practical_content", "practical_equipment"
    ].forEach(function (key) {
        aiData[key] = aiData[key] || "";
    });
}

// 将自动配图插入到讲授新课的中间位置（每篇教案只放一张，避免堆在文章末尾）
// 将自动配图分布插入到讲授新课的不同小节中（多张图不连续，且默认居中）
function appendAutoImageMarkers(aiData, images) {
    if (!images || images.length === 0) return;
    var text = aiData.process_new || "";
    var lines = text.split("\n");
    var titleIndexes = [];
    for (var i = 0; i < lines.length; i++) {
        if (/^\s*\d+\s*[\.．、]\s*/.test(lines[i])) titleIndexes.push(i);
    }

    var positions = [];
    for (var index = 0; index < images.length; index++) {
        var position;
        if (titleIndexes.length >= index + 2) {
            // 依次放在第 2、3… 个小节标题之前，图与图之间至少隔着一段内容
            position = titleIndexes[index + 1];
        } else if (lines.length > 4) {
            position = Math.max(1, Math.floor(lines.length * (index + 1) / (images.length + 1)));
        } else {
            position = lines.length;
        }
        positions.push(position);
    }
    // 从后往前插入，避免前面的插入导致后面的索引偏移
    positions.sort(function (a, b) { return b - a; });
    for (var p = 0; p < positions.length; p++) {
        lines.splice(positions[p], 0, "{{" + images[p].id + "}}");
    }
    aiData.process_new = lines.join("\n");
}

async function appendImagesSection(images) {
    if (!images || images.length === 0) return;
    await Word.run(async (context) => {
        var body = context.document.body;
        var heading = body.insertParagraph("配图", "End");
        heading.font.name = "宋体";
        heading.font.size = 12;
        heading.font.bold = true;
        images.forEach(function (img, index) {
            try {
                var pureBase64 = img.base64.split(",")[1];
                body.insertParagraph("", "End");
                var pic = body.insertInlinePictureFromBase64(pureBase64, "End");
                pic.lockAspectRatio = true;
                pic.width = 220;
                try { pic.getRange().paragraphAlignment = "centered"; } catch (e) { /* 忽略 */ }
                var caption = body.insertParagraph("图" + (index + 1) + "  " + (img.desc || ""), "End");
                caption.alignment = "centered";
                caption.font.name = "宋体";
                caption.font.size = 10.5;
                caption.font.color = "#8E8E93";
            } catch (imageError) { /* 忽略单张失败 */ }
        });
        await context.sync();
    });
}

// ========== 自动保存辅助（写入完成后另存到「设置 → 保存位置」） ==========

// 导出当前文档为 base64（docx）
function exportDocumentBase64() {
    return new Promise(function (resolve, reject) {
        if (!Office || !Office.context || !Office.context.document) {
            reject(new Error("当前环境不支持导出文档"));
            return;
        }
        Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 65536 }, function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) {
                reject(new Error("导出文档失败：" + (result.error && result.error.message ? result.error.message : "未知错误")));
                return;
            }
            var file = result.value;
            var slices = [];
            var index = 0;
            function next() {
                file.getSliceAsync(index, function (sliceResult) {
                    if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
                        try { file.closeAsync(); } catch (e) { /* 忽略 */ }
                        reject(new Error("读取文档分片失败"));
                        return;
                    }
                    slices = slices.concat(sliceResult.value.data);
                    index++;
                    if (index >= file.sliceCount) {
                        try { file.closeAsync(); } catch (e) { /* 忽略 */ }
                        if (!window.SchemaConfig || typeof window.SchemaConfig.blobToBase64 !== "function") {
                            reject(new Error("桌面端未连接，无法保存文件"));
                            return;
                        }
                        var blob = new Blob([new Uint8Array(slices)], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
                        window.SchemaConfig.blobToBase64(blob).then(resolve).catch(reject);
                    } else {
                        next();
                    }
                });
            }
            next();
        });
    });
}

// 依据命名规则生成保存文件名
function buildDocFileName(formData, aiData, forceTopic) {
    var validParts = [];
    for (var i = 0; i < 4; i++) {
        var val = CONFIG.namingVals[i];
        var actualStr = "";
        if (val === "课题") actualStr = formData.topic || "";
        else if (val === "授课教师") actualStr = formData.teacher || "";
        else if (val === "日期") actualStr = formData.date || "";
        else if (val === "教学目的") actualStr = (aiData && aiData.objectives) ? aiData.objectives : "";
        else actualStr = val;
        if (actualStr && String(actualStr).trim() !== "") {
            validParts.push({ str: String(actualStr).trim(), originalIndex: i });
        }
    }
    var fileName = "";
    for (var j = 0; j < validParts.length; j++) {
        fileName += validParts[j].str;
        if (j < validParts.length - 1) {
            fileName += CONFIG.namingSeps[validParts[j].originalIndex];
        }
    }
    if (!fileName) fileName = "文档";
    var namingHasTopic = (CONFIG.namingVals || []).indexOf("课题") !== -1;
    if (forceTopic && !namingHasTopic && formData && formData.topic) {
        fileName = formData.topic + "-" + fileName;
    }
    if (formData && formData.courseType === "实训课") fileName = "实训-" + fileName;
    return fileName + ".docx";
}

// 另存当前文档到指定保存位置（桌面端「设置 → 保存位置」）
async function autoSaveDocument(formData, aiData, forceTopic) {
    if (!window.SchemaConfig || typeof window.SchemaConfig.saveDocument !== "function") {
        throw new Error("桌面端未连接，无法自动保存");
    }
    var fileName = buildDocFileName(formData, aiData, forceTopic);
    var base64 = await exportDocumentBase64();
    return await window.SchemaConfig.saveDocument(fileName, base64);
}

// ========== Word 教案生成核心调度 ==========
async function handleGenerate() {
    var btn = document.getElementById("generate-btn");
    var saveBtn = document.getElementById("save-doc-btn");
    var selectedItem = document.querySelector(".topic-item.selected");
    var topicEl = document.getElementById("topic");

    var selectedSpan = selectedItem ? selectedItem.querySelector(".topic-text-span") : null;
    var finalTopic = selectedSpan ? selectedSpan.innerText.trim() : (topicEl ? topicEl.value : "");

    clearStatus();
    if (saveBtn) saveBtn.classList.remove("show");

    var courseEl = document.getElementById("course");
    var classEl = document.getElementById("class-input-val");
    var currentCourse = courseEl ? courseEl.value.trim() : "";
    var currentClass = classEl ? classEl.value.trim() : "";

    if (!currentCourse) {
        if (courseEl && courseEl.parentElement) {
            courseEl.parentElement.classList.add("error-flash");
            setTimeout(function () { courseEl.parentElement.classList.remove("error-flash"); }, 400);
        }
        showStatus("请填写课程名称", "error");
        return;
    }
    if (!currentClass) {
        if (classEl && classEl.parentElement) {
            classEl.parentElement.classList.add("error-flash");
            setTimeout(function () { classEl.parentElement.classList.remove("error-flash"); }, 400);
        }
        showStatus("请选择或填写授课班级", "error");
        return;
    }
    if (!finalTopic) {
        var tw = document.getElementById("topic-wrapper");
        if (tw) {
            tw.classList.add("error-flash");
            setTimeout(function () { tw.classList.remove("error-flash"); }, 400);
        }
        showStatus("请填写或生成章节课题", "error");
        return;
    }
    if (!CONFIG.teacher || !CONFIG.major) {
        var desktopUserBtn = document.getElementById("nav-desktop");
        if (desktopUserBtn) {
            desktopUserBtn.classList.add("error-flash");
            setTimeout(function () { desktopUserBtn.classList.remove("error-flash"); }, 400);
        }
        showStatus("请先在桌面端 SchemaAI 的「用户设置」中配置教师信息", "error");
        return;
    }
    if (!CONFIG.url) {
        var desktopApiBtn = document.getElementById("nav-desktop");
        if (desktopApiBtn) {
            desktopApiBtn.classList.add("error-flash");
            setTimeout(function () { desktopApiBtn.classList.remove("error-flash"); }, 400);
        }
        showStatus("请先在桌面端 SchemaAI 的「设置」中配置接口", "error");
        return;
    }

    var typeRadio = document.querySelector('input[name="courseType"]:checked');
    var contentEl = document.getElementById("content");
    var needPostscriptEl = document.getElementById("need-postscript");

    var formData = {
        teacher: CONFIG.teacher, major: CONFIG.major, classStr: currentClass,
        course: currentCourse, topic: finalTopic,
        courseType: typeRadio ? typeRadio.value : "理论课",
        contentInfo: contentEl ? (contentEl.value || "无") : "无",
        needPostscript: needPostscriptEl ? needPostscriptEl.checked : true,
        date: new Date().getFullYear() + "年" + String(new Date().getMonth() + 1).padStart(2, '0') + "月" + String(new Date().getDate()).padStart(2, '0') + "日"
    };
    lastFormData = formData;

    try {
        if (btn) { btn.disabled = true; btn.innerText = "处理中..."; }

        var pc = document.getElementById("progress-container");
        var pb = document.getElementById("progress-bar");
        if (pc) pc.style.display = "block";
        if (pb) pb.style.width = "10%";

        var modelNameDisplay = CONFIG.model || "AI模型";

        // 手动插入的图片优先（发送给 AI）；没有手动图片时由 AI 生成搜索词后再搜图
        var manualImages = (uploadedImages || []).slice();
        var imagesForAI = manualImages;
        var autoImages = [];
        showStatus("正在请求 " + modelNameDisplay + "...", "info");

        let aiResponseJSON = await fetchLessonPlanFromAI(formData, imagesForAI);

        if (formData.courseType === "理论课") {
            aiResponseJSON.practical_content = "";
            aiResponseJSON.practical_equipment = "";
        }
        if (!formData.needPostscript) {
            aiResponseJSON.postscript = "";
        }
        lastAiData = aiResponseJSON;

        if (pb) pb.style.width = "70%";
        showStatus("等待 " + modelNameDisplay + " 响应...", "info");

        // 自动配图：AI 已根据章节内容给出搜索词与图注，搜索后插入
        if (manualImages.length === 0) {
            showStatus("正在搜索图片", "info");
            autoImages = await searchAndVerifyImages(formData, aiResponseJSON, finalTopic);
        }
        var imagesForWrite = manualImages.length > 0 ? manualImages : autoImages;
        if (autoImages.length > 0) {
            var autoMarkers = autoImages.map(function (img) { return "{{" + img.id + "}}"; }).join("\n");
            aiResponseJSON.process_new = (aiResponseJSON.process_new || "") + "\n" + autoMarkers;
        }

        var writeResult = await writeToWord(formData, aiResponseJSON, imagesForWrite);
        var insertedImages = (writeResult && writeResult.imagesInserted) || 0;
        // 手动图片：若 AI 未在正文引用，则确保图片仍然出现在文档中
        if (manualImages.length > 0 && insertedImages === 0) {
            try {
                await appendImagesSection(manualImages);
            } catch (imageError) {
                console.warn("自动配图追加失败", imageError);
            }
        }

        // 写入完成后自动另存到「设置 → 保存位置」
        var savedText = "";
        try {
            await autoSaveDocument(formData, aiResponseJSON, false);
        } catch (saveError) {
            console.warn("自动保存失败", saveError);
        }

        if (pb) pb.style.width = "100%";
        showStatus("文档写入完成", "success");
        setTimeout(function () {
            if (pc) pc.style.display = "none";
            if (saveBtn) saveBtn.classList.add("show");
        }, 1000);
    } catch (error) {
        var pb2 = document.getElementById("progress-bar");
        if (pb2) pb2.style.background = "var(--error-color)";
        showStatus("运行异常：" + error.message, "error");
    } finally {
        if (btn) {
            btn.disabled = false;
            setTimeout(function () {
                btn.innerText = "执行写入";
                var pb3 = document.getElementById("progress-bar");
                if (pb3) pb3.style.background = "";
            }, 2500);
        }
    }
}

// ========== 批量写入：AI 拆题后的所有课题逐个生成并写入 ==========
async function handleBatchGenerate() {
    var btn = document.getElementById("batch-write-btn");
    var genBtn = document.getElementById("generate-btn");
    var saveBtn = document.getElementById("save-doc-btn");
    clearStatus();
    if (saveBtn) saveBtn.classList.remove("show");

    var baseFormData = currentWordFormData("");
    if (!baseFormData.course) { showStatus("请填写课程名称", "error"); return; }
    if (!baseFormData.classStr) { showStatus("请选择或填写授课班级", "error"); return; }
    if (!CONFIG.teacher || !CONFIG.major) { showStatus("请先在桌面端 SchemaAI 的「用户设置」中配置教师信息", "error"); return; }
    if (!CONFIG.url) { showStatus("请先在桌面端 SchemaAI 的「设置」中配置接口", "error"); return; }

    var topics = collectBatchTopics();
    if (topics.length === 0) {
        showStatus("请先使用 AI 拆解课题，或填写章节课题", "error");
        return;
    }

    var pc = document.getElementById("progress-container");
    var pb = document.getElementById("progress-bar");
    try {
        if (btn) { btn.disabled = true; btn.innerText = "批量处理中..."; }
        if (genBtn) genBtn.disabled = true;
        if (pc) pc.style.display = "block";
        if (pb) pb.style.width = "5%";

        var failures = [];
        for (var i = 0; i < topics.length; i++) {
            var topic = topics[i];
            lastFormData = Object.assign({}, baseFormData, {
                topic: topic,
                autoPractical: true,
                courseType: "理论课"
            });
            showStatus("批量写入 " + (i + 1) + "/" + topics.length + "：" + topic, "info");
            if (pb) pb.style.width = Math.round(5 + (i / topics.length) * 85) + "%";

            try {
                // 1) 每个课题都必须有理论课教案
                var theoryData = Object.assign({}, lastFormData, { courseType: "理论课" });
                var theoryAi = await fetchLessonPlanFromAI(theoryData, []);
                normalizeLessonFields(theoryAi);
                // AI 填写了实训内容 => 该课题还需要额外的实操课教案
                var needPractical = !!(
                    (theoryAi.practical_content && theoryAi.practical_content.trim()) ||
                    (theoryAi.practical_equipment && theoryAi.practical_equipment.trim())
                );
                var theoryWrite = Object.assign({}, theoryAi, { practical_content: "", practical_equipment: "" });
                if (!theoryData.needPostscript) theoryWrite.postscript = "";
                var theoryImages = await searchAndVerifyImages(theoryData, theoryAi, topic);
                appendAutoImageMarkers(theoryWrite, theoryImages);
                lastAiData = theoryAi;
                await writeToWord(theoryData, theoryWrite, theoryImages);
                await autoSaveDocument(theoryData, theoryWrite, true);

                // 2) AI 判断需要实训课时，再生成并另存一份实操课教案
                if (needPractical) {
                    var practicalData = Object.assign({}, lastFormData, { courseType: "实训课" });
                    var practicalAi = await fetchLessonPlanFromAI(practicalData, []);
                    normalizeLessonFields(practicalAi);
                    practicalAi.practical_content = practicalAi.practical_content || "分组进行实物操作与设备使用训练";
                    practicalAi.practical_equipment = practicalAi.practical_equipment || "实训台、常用工具与检测仪器";
                    if (!practicalData.needPostscript) practicalAi.postscript = "";
                    var practicalImages = await searchAndVerifyImages(practicalData, practicalAi, topic);
                    appendAutoImageMarkers(practicalAi, practicalImages);
                    await writeToWord(practicalData, practicalAi, practicalImages);
                    await autoSaveDocument(practicalData, practicalAi, true);
                }

                showStatus("已完成 " + (i + 1) + "/" + topics.length + "：" + topic, "info");
            } catch (topicError) {
                failures.push(topic + "：" + topicError.message);
            }
            if (pb) pb.style.width = Math.round(5 + ((i + 1) / topics.length) * 90) + "%";
        }

        if (pb) pb.style.width = "100%";
        if (failures.length > 0) {
            console.warn("批量写入部分失败: ", failures);
        }
        showStatus("批量写入完成", "success");
        if (saveBtn) saveBtn.classList.add("show");
    } catch (error) {
        var pb2 = document.getElementById("progress-bar");
        if (pb2) pb2.style.background = "var(--error-color)";
        showStatus("批量写入异常：" + error.message, "error");
    } finally {
        if (btn) {
            btn.disabled = false;
            setTimeout(function () {
                btn.innerText = "批量写入";
                var pb3 = document.getElementById("progress-bar");
                if (pb3) pb3.style.background = "";
            }, 3000);
        }
        if (genBtn) genBtn.disabled = false;
    }
}

async function fetchLessonPlanFromAI(data, imagesOverride) {
    var activeImages = imagesOverride || uploadedImages || [];
    let rolePrompt = `身份：上海中等职业技术学校专业教师。专业：${data.major}，课程：${data.course}，课题：${data.topic}。`;
    if (data.courseType === "实训课") {
        rolePrompt = `身份：上海中等职业技术学校【实训指导高级教师】。正在实训车间指导实操。专业：${data.major}，实操课题：${data.topic}。`;
    }

    let systemPrompt = `${rolePrompt}
请根据上述课题进行教案设计。思考完成后，输出标准 JSON 对象，包含以下键名：
- "objectives": 教学目的（20字左右简明概述）
- "process_org": 组织教学方法（如实物演示、案例导入、互动问答）
- "process_new": 讲授新课（350字左右，按 '1. 标题\\n正文' 分段阐述）
- "focus": 教学重点（3条左右，以 1. 2. 3. 序号分行排列）
- "difficulties": 教学难点（1-2条，以 1. 2. 3. 序号分行排列）
- "aids": 教学辅助手段（逗号分隔）
- "process_summary": 归纳小结（简短总结重点）
- "process_hw": 课后作业（具体作业要求，无需序号）
- "postscript": 教学后记（教学反思）
- "practical_content": 实训内容简述（理论课可留空）
- "practical_equipment": 实训设备清单（理论课可留空）
- "image_queries": 用于配图搜索的数组，必须恰好 2 项；每项为 {"query": "具体中文图片搜索词（要具体到部件/结构/操作，并包含“结构图/原理图/实物位置图/拆装图”等图片类型词，例如“发动机冷却系统组成结构图 水泵 节温器”）", "caption": "图注（20字以内，直接描述图片内容，例如“发动机冷却系统组成示意图”，禁止写“相关示意图”）"}`;

    if (data.courseType === "实训课") {
        systemPrompt += "\n实训要求：讲授新课和组织教学围绕实物拆装与设备操作展开，设计学生分组实操环节。";
    }

    if (data.contentInfo && data.contentInfo.trim() !== '无' && data.contentInfo.trim() !== '') {
        systemPrompt += `\n核心教学内容补充：${data.contentInfo}`;
    }

    // 批量写入：由模型自行判断本课题是否需要实训内容
    if (data.autoPractical) {
        systemPrompt += `\n实训判断要求：请自行判断本课题是否适合安排实训内容。若适合，请围绕实物操作/设备使用设计讲授新课，并填写 practical_content（实训内容简述）与 practical_equipment（实训设备清单）；若不适合，则两项留空字符串。`;
    }

    const headers = { "Content-Type": "application/json" };
    if (CONFIG.key) headers["Authorization"] = "Bearer " + CONFIG.key;

    let messagesPayload = [];
    if (activeImages.length > 0) {
        let imgInstructions = "\n\n已上传配图：\n";
        activeImages.forEach((img, i) => {
            imgInstructions += `${i + 1}. 配图描述: "${img.desc || '辅助配图'}" (占位符代码: {{${img.id}}})\n`;
        });
        imgInstructions += "请在 process_new（讲授新课）需要配图的位置，独占一行写入对应的占位符代码（如 {{IMG_xxx}}）。";
        systemPrompt += imgInstructions;

        let contentArray = [{ type: "text", text: systemPrompt }];
        activeImages.forEach(img => {
            let pureBase64 = img.base64.split(',')[1];
            contentArray.push({ type: "image_url", image_url: { url: "data:image/jpeg;base64," + pureBase64 } });
        });
        messagesPayload = [{ role: "user", content: contentArray }];
    } else {
        messagesPayload = [{ role: "user", content: systemPrompt }];
    }

    async function makeRequest(payload) {
        // 经桌面端转发，避免 Office WebView2 的跨域限制
        let jsonRes = await requestAIChat({
            model: CONFIG.model,
            messages: payload,
            max_tokens: 16384,
            temperature: 0.6
        });

        let choice = jsonRes.choices && jsonRes.choices[0];
        if (!choice) throw new Error("模型未返回任何有效 choice");

        let rawContent = (choice.message && choice.message.content) ? choice.message.content : "";
        let reasoningContent = (choice.message && choice.message.reasoning_content) ? choice.message.reasoning_content : "";

        return rawContent.trim() ? rawContent : reasoningContent;
    }

    function rescueJSONFromText(text) {
        const result = {};
        const fields = ["objectives", "process_org", "process_new", "focus", "difficulties", "aids", "process_summary", "process_hw", "postscript", "practical_content", "practical_equipment"];

        fields.forEach(field => {
            const regex = new RegExp(`"${field}"\\s*:\\s*"([\\s\\S]*?)(?="\\s*,\\s*"[a-zA-Z_]+"|"\\s*\\})`, "i");
            const match = text.match(regex);
            if (match) {
                result[field] = match[1].replace(/\\n/g, "\n").replace(/\\"/g, '"').trim();
            } else {
                result[field] = "";
            }
        });

        if (result.process_new || result.objectives) {
            return result;
        }
        throw new Error("模型未能输出完整教案结构，请重新生成");
    }

    function parseResponse(rawText) {
        if (!rawText || !rawText.trim()) throw new Error("模型返回内容为空");

        rawText = rawText.replace(/<think>[\s\S]*?<\/think>/g, "").trim();

        const codeBlockMatch = rawText.match(/\x60{3}(?:json)?\s*([\s\S]*?)\s*\x60{3}/i);
        if (codeBlockMatch) {
            rawText = codeBlockMatch[1].trim();
        }

        let startIndex = rawText.indexOf("{");
        let endIndex = rawText.lastIndexOf("}");

        if (startIndex !== -1 && endIndex !== -1 && endIndex > startIndex) {
            rawText = rawText.substring(startIndex, endIndex + 1);
        }

        try {
            return JSON.parse(rawText);
        } catch (e) {
            let safeText = rawText.replace(/\r/g, "").replace(/\n/g, "\\n").replace(/,\s*\}/g, "}");
            try {
                return JSON.parse(safeText);
            } catch (e2) {
                return rescueJSONFromText(rawText);
            }
        }
    }

    try {
        const rawText = await makeRequest(messagesPayload);
        return parseResponse(rawText);
    } catch (error) {
        if (activeImages.length === 0) throw error;

        const missingDescs = activeImages.some(img => !img.desc || img.desc.trim() === "");
        if (missingDescs) {
            throw new Error("当前模型不支持多模态识别，请点击图片填写“辅助描述”");
        }

        const fallbackPayload = [{ role: "user", content: systemPrompt }];
        const rawText = await makeRequest(fallbackPayload);
        return parseResponse(rawText);
    }
}

async function writeToWord(formData, aiData, imagesOverride) {
    var activeImages = imagesOverride || uploadedImages || [];
    return Word.run(async (context) => {
        const contentMapping = {
            "cc_teacher": formData.teacher || "", "cc_date": formData.date || "", "cc_major": formData.major || "",
            "cc_class": formData.classStr || "", "cc_course": formData.course || "",
            "cc_topic": formData.topic || "", "cc_course_type": formData.courseType.replace("课", "") || "",
            "cc_objectives": String(aiData.objectives || ""), "cc_prac_content": String(aiData.practical_content || ""),
            "cc_prac_equip": String(aiData.practical_equipment || ""), "cc_focus": String(aiData.focus || ""),
            "cc_difficulties": String(aiData.difficulties || ""), "cc_aids": String(aiData.aids || ""),
            "process_org": String(aiData.process_org || ""), "cc_process_org": String(aiData.process_org || ""),
            "cc_process_new": String(aiData.process_new || ""),
            "cc_process_summary": String(aiData.process_summary || ""), "cc_process_hw": String(aiData.process_hw || ""),
            "cc_postscript": String(aiData.postscript || "")
        };

        function isTitleLine(line) {
            const trimmed = line.trim();
            return /^\d+([\.．、]\d+)*[\.．、]\s*[^\s\d]/.test(trimmed);
        }

        const allControls = context.document.contentControls;
        allControls.load("items/tag, items/title");
        await context.sync();

        let writeCount = 0;
        let imgCounter = 1;
        const targetKeys = ["cc_process_org", "process_org", "cc_process_new", "cc_process_summary", "cc_process_hw", "cc_course_type"];
        const headerKeys = ["cc_teacher", "cc_date", "cc_major", "cc_class", "cc_course", "cc_topic"];

        for (const [key, rawText] of Object.entries(contentMapping)) {
            let finalRawText = rawText || " ";

            const targetControls = allControls.items.filter(c => c.tag === key || c.title === key);
            let cleanText = finalRawText.replace(/\*\*/g, "").replace(/\*/g, "").replace(/#/g, "").replace(/（字数：.*?）/g, "").replace(/\(字数[：:].*?\)/g, "");
            cleanText = cleanText.replace(/\n\s*\n+/g, "\n").trim();

            for (const targetControl of targetControls) {
                let isFirstInsert = true;

                if (key === "cc_process_new" && activeImages.length > 0) {
                    // 注意：图片占位符 ID 可能包含下划线（如 AUTOIMG_1_xxxx），必须匹配完整 ID
                    let parts = cleanText.split(/(\{\{\s*[A-Za-z0-9_]+\s*\}\})/).filter(p => p !== "");

                    if (parts.length === 0) {
                        let r = targetControl.insertText(" ", "Replace");
                        r.font.spacing = 1;
                    }

                    for (let part of parts) {
                        let match = part.match(/^\{\{\s*([A-Za-z0-9_]+)\s*\}\}$/);
                        if (match) {
                            let imgObj = activeImages.find(i => i.id === match[1]);
                            if (imgObj) {
                                targetControl.insertText("\n", "End");
                                targetControl.insertText("\n", "End");
                                // 图片单独成段并居中
                                targetControl.insertParagraph("", "End");
                                let inserted = false;
                                try {
                                    let pureBase64 = imgObj.base64.split(',')[1];
                                    let pic = targetControl.insertInlinePictureFromBase64(pureBase64, "End");
                                    pic.lockAspectRatio = true;
                                    pic.width = 165;
                                    try {
                                        let picRange = pic.getRange();
                                        picRange.paragraphAlignment = "centered";
                                    } catch (centerError) { /* 居中失败不影响插入 */ }
                                    inserted = true;
                                } catch (pictureError) {
                                    // Office 接口插入 base64 失败时，尝试直接用原图链接插入
                                    if (imgObj.link) {
                                        try {
                                            let safeLink = String(imgObj.link).replace(/&/g, "&amp;").replace(/"/g, "&quot;");
                                            let linkRange = targetControl.insertHtml('<img src="' + safeLink + '" width="165" />', "End");
                                            try { linkRange.paragraphAlignment = "centered"; } catch (e2) { /* 忽略 */ }
                                            inserted = true;
                                        } catch (linkError) {
                                            inserted = false;
                                        }
                                    }
                                }
                                if (!inserted) {
                                    targetControl.insertText("（图片插入失败）", "End");
                                }

                                let descriptionStr = imgObj.desc || "辅助配图";
                                let captionText = "图" + imgCounter + "  " + descriptionStr;
                                try {
                                    // 图注单独成段并居中
                                    let captionParagraph = targetControl.insertParagraph(captionText, "End");
                                    captionParagraph.alignment = "centered";
                                    captionParagraph.font.name = "宋体";
                                    captionParagraph.font.size = 10.5;
                                    captionParagraph.font.color = "#8E8E93";
                                    captionParagraph.font.spacing = 1;
                                    captionParagraph.font.bold = false;
                                } catch (captionError) {
                                    let captionRange = targetControl.insertText("\n" + captionText, "End");
                                    captionRange.font.name = "宋体";
                                    captionRange.font.size = 10.5;
                                    captionRange.font.color = "#8E8E93";
                                    captionRange.font.spacing = 1;
                                    captionRange.font.bold = false;
                                }

                                imgCounter++;
                                isFirstInsert = false;
                            }
                        } else {
                            let lines = part.split("\n");
                            for (let line of lines) {
                                if (line.trim() !== "") {
                                    let insertStr = isFirstInsert ? line.trim() : "\n" + line.trim();
                                    let textRange = targetControl.insertText(insertStr, isFirstInsert ? "Replace" : "End");
                                    textRange.font.name = "宋体";
                                    textRange.font.size = 12;
                                    textRange.font.color = "#1C1C1E";
                                    textRange.font.spacing = 1;
                                    textRange.font.bold = isTitleLine(line);
                                    isFirstInsert = false;
                                }
                            }
                        }
                    }
                } else {
                    let lines = cleanText.split("\n");
                    for (let line of lines) {
                        let trimmedLine = line.trim();
                        if (trimmedLine !== "" || isFirstInsert) {
                            let insertStr = isFirstInsert ? (trimmedLine || " ") : "\n" + trimmedLine;
                            let r = targetControl.insertText(insertStr, isFirstInsert ? "Replace" : "End");

                            if (headerKeys.includes(key)) {
                                r.font.name = "宋体";
                                r.font.size = 12;
                                r.font.bold = false;
                            } else if (targetKeys.includes(key)) {
                                r.font.name = "宋体";
                                r.font.size = 12;
                                r.font.color = "#1C1C1E";
                                r.font.spacing = 1;
                                r.font.bold = isTitleLine(line);
                            } else {
                                r.font.spacing = 1;
                                r.font.bold = false;
                            }
                            isFirstInsert = false;
                        }
                    }
                }
                writeCount++;
            }
        }
        await context.sync();
        if (writeCount === 0) throw new Error("未检测到占位控件");
        return { writeCount: writeCount, imagesInserted: imgCounter - 1 };
    }).catch(e => {
        if (e instanceof OfficeExtension.Error && e.code === "AccessDenied") throw new Error("文档只读");
        throw e;
    });
}

function handleSaveDocument() {
    if (!lastFormData) return;

    let validParts = [];
    for (let i = 0; i < 4; i++) {
        let val = CONFIG.namingVals[i];
        let actualStr = "";
        if (val === '课题') actualStr = lastFormData.topic || "";
        else if (val === '授课教师') actualStr = lastFormData.teacher || "";
        else if (val === '日期') actualStr = lastFormData.date || "";
        else if (val === '教学目的') actualStr = (lastAiData && lastAiData.objectives) ? lastAiData.objectives : "";
        else actualStr = val;

        if (actualStr && actualStr.trim() !== "") {
            validParts.push({ str: actualStr.trim(), originalIndex: i });
        }
    }

    let fileName = "";
    for (let j = 0; j < validParts.length; j++) {
        fileName += validParts[j].str;
        if (j < validParts.length - 1) {
            fileName += CONFIG.namingSeps[validParts[j].originalIndex];
        }
    }

    if (!fileName) fileName = "文档";
    if (lastFormData.courseType === "实训课") fileName = "实训-" + fileName;
    fileName += ".docx";

    showStatus("准备保存...", "info");
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 65536 }, function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
            var file = result.value;
            var slicesReceived = 0, sliceCount = file.sliceCount;
            var docData = [];
            getSlice(file, 0);

            function getSlice(file, nextSlice) {
                file.getSliceAsync(nextSlice, function (sliceResult) {
                    if (sliceResult.status === Office.AsyncResultStatus.Succeeded) {
                        docData = docData.concat(sliceResult.value.data);
                        slicesReceived++;
                        if (slicesReceived === sliceCount) {
                            file.closeAsync();
                            var u8Array = new Uint8Array(docData);
                            var blob = new Blob([u8Array], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });

                            (async () => {
                                try {
                                    if (window.SchemaConfig && window.SchemaConfig.isOnline()) {
                                        try {
                                            var b64 = await window.SchemaConfig.blobToBase64(blob);
                                            var saved = await window.SchemaConfig.saveDocument(fileName, b64);
                                            showStatus("已保存到 " + saved.path, "success");
                                            return;
                                        } catch (desktopErr) {
                                            /* 桌面端保存失败，回退到原有保存方式 */
                                        }
                                    }
                                    if (window.showSaveFilePicker) {
                                        const fileHandle = await window.showSaveFilePicker({
                                            suggestedName: fileName,
                                            types: [{
                                                description: 'Word 文档',
                                                accept: { 'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'] }
                                            }]
                                        });
                                        const writable = await fileHandle.createWritable();
                                        await writable.write(blob);
                                        await writable.close();
                                        showStatus("保存成功", "success");
                                    } else {
                                        var url = window.URL.createObjectURL(blob);
                                        var a = document.createElement("a");
                                        a.href = url;
                                        a.download = fileName;
                                        document.body.appendChild(a);
                                        a.click();
                                        window.URL.revokeObjectURL(url);
                                        document.body.removeChild(a);
                                        showStatus("下载完成", "success");
                                    }
                                } catch (err) {
                                    if (err.name !== 'AbortError') showStatus("保存失败", "error");
                                }
                            })();
                        } else {
                            getSlice(file, ++nextSlice);
                        }
                    } else {
                        file.closeAsync();
                        showStatus("数据处理失败", "error");
                    }
                });
            }
        } else {
            showStatus("获取文档接口异常", "error");
        }
    });
}

// ========== 页面专属事件绑定 ==========
document.addEventListener("DOMContentLoaded", function () {
    var genBtn = document.getElementById("generate-btn");
    if (genBtn) genBtn.addEventListener("click", handleGenerate);

    var saveDocBtn = document.getElementById("save-doc-btn");
    if (saveDocBtn) saveDocBtn.addEventListener("click", handleSaveDocument);

    var batchBtn = document.getElementById("batch-write-btn");
    if (batchBtn) batchBtn.addEventListener("click", handleBatchGenerate);

    var aiTopicBtn = document.getElementById("ai-topic-btn");
    if (aiTopicBtn) {
        aiTopicBtn.addEventListener("click", function () {
            var courseInput = document.getElementById("course");
            var topicInput = document.getElementById("topic");

            clearStatus();
            if (!courseInput || !courseInput.value) {
                if (courseInput && courseInput.parentElement) courseInput.parentElement.classList.add("error-flash");
                setTimeout(function () { if (courseInput && courseInput.parentElement) courseInput.parentElement.classList.remove("error-flash"); }, 400);
                showStatus("请先填写课程名称", "error");
                return;
            }
            if (!topicInput || !topicInput.value) {
                var tw = document.getElementById("topic-wrapper");
                if (tw) tw.classList.add("error-flash");
                setTimeout(function () { if (tw) tw.classList.remove("error-flash"); }, 400);
                showStatus("请先填写章节课题大类", "error");
                return;
            }
            fetchAndRenderTopics(3, false);
        });
    }

    var topicEl = document.getElementById("topic");
    if (topicEl) {
        topicEl.addEventListener("input", function () {
            document.querySelectorAll(".topic-item").forEach(function (el) { el.classList.remove("selected"); });
        });
    }

    var courseArrow = document.getElementById("course-arrow-zone");
    var courseDropdown = document.getElementById("course-select-dropdown");
    var courseDisplay = document.getElementById("course-select-display");
    if (courseArrow && courseDropdown && courseDisplay) {
        courseArrow.addEventListener("click", function (e) {
            e.stopPropagation();
            var isOpen = courseDropdown.style.display === "block";
            document.querySelectorAll(".custom-select-dropdown").forEach(function (d) { d.style.display = "none"; });
            document.querySelectorAll(".custom-select-display").forEach(function (d) { d.classList.remove("active"); });
            if (!isOpen) {
                courseDropdown.style.display = "block";
                courseDisplay.classList.add("active");
            }
        });
    }

    var classArrow = document.getElementById("class-arrow-zone");
    var classDropdown = document.getElementById("class-select-dropdown");
    var classDisplay = document.getElementById("class-select-display");
    if (classArrow && classDropdown && classDisplay) {
        classArrow.addEventListener("click", function (e) {
            e.stopPropagation();
            var isOpen = classDropdown.style.display === "block";
            document.querySelectorAll(".custom-select-dropdown").forEach(function (d) { d.style.display = "none"; });
            document.querySelectorAll(".custom-select-display").forEach(function (d) { d.classList.remove("active"); });
            if (!isOpen) {
                classDropdown.style.display = "block";
                classDisplay.classList.add("active");
            }
        });
    }

    var courseInputEl = document.getElementById("course");
    if (courseInputEl) {
        courseInputEl.addEventListener("change", function () {
            var c = this.value.trim();
            if (!c) return;
            autoSelectClassForCourse(c);
            if (!Array.isArray(CONFIG.courses)) CONFIG.courses = [];
            if (CONFIG.courses.indexOf(c) === -1) {
                CONFIG.courses.push(c);
                saveStorage();
                if (window.SchemaConfig) window.SchemaConfig.addToLibrary("courses", c);
            }
        });
    }

    var classInputEl = document.getElementById("class-input-val");
    if (classInputEl) {
        var recordClassLibrary = function () {
            var c = classInputEl.value.trim();
            if (!c) return;
            if (!Array.isArray(CONFIG.classes)) CONFIG.classes = [];
            if (CONFIG.classes.indexOf(c) === -1) {
                CONFIG.classes.push(c);
                saveStorage();
                if (window.SchemaConfig) window.SchemaConfig.addToLibrary("classes", c);
            }
        };
        classInputEl.addEventListener("change", recordClassLibrary);
        classInputEl.addEventListener("blur", recordClassLibrary);
    }

    var clipboardBtn = document.getElementById("clipboard-img-btn");
    if (clipboardBtn) {
        clipboardBtn.addEventListener("click", function () {
            showStatus("受限，请使用 Ctrl+V 粘贴图片", "warn");
        });
    }

    document.addEventListener("paste", function (e) {
        if (e.target.tagName === "INPUT" || e.target.tagName === "TEXTAREA") return;
        if (!e.clipboardData) return;

        var items = e.clipboardData.items;
        for (var i = 0; i < items.length; i++) {
            if (items[i].type.indexOf("image") !== -1) {
                e.preventDefault();
                var blob = items[i].getAsFile();
                var reader = new FileReader();
                reader.onload = function (event) {
                    uploadedImages.push({ id: "IMG_" + Math.random().toString(36).substr(2, 6), base64: event.target.result, desc: "" });
                    renderImageGallery();
                    showStatus("提取成功", "success");
                };
                reader.readAsDataURL(blob);
                return;
            }
        }
    });

    var addImgBtn = document.getElementById("add-img-btn");
    if (addImgBtn) {
        addImgBtn.addEventListener("click", function () {
            var input = document.getElementById("img-upload-input");
            if (input) input.click();
        });
    }

    var imgUploadInput = document.getElementById("img-upload-input");
    if (imgUploadInput) {
        imgUploadInput.addEventListener("change", function (e) {
            var files = Array.from(e.target.files);
            files.forEach(function (file) {
                var reader = new FileReader();
                reader.onload = function (event) {
                    var id = "IMG_" + Math.random().toString(36).substr(2, 6);
                    uploadedImages.push({ id: id, base64: event.target.result, desc: "" });
                    renderImageGallery();
                };
                reader.readAsDataURL(file);
            });
            e.target.value = "";
        });
    }

    var overlay = document.getElementById("modal-overlay");
    document.querySelectorAll(".btn-cancel").forEach(function (btn) { btn.addEventListener("click", function () { if (overlay) overlay.classList.remove("open"); }); });
    if (overlay) overlay.addEventListener("click", function (e) { if (e.target === overlay) overlay.classList.remove("open"); });

    var saveImgDescBtn = document.getElementById("save-img-desc");
    if (saveImgDescBtn) {
        saveImgDescBtn.addEventListener("click", function () {
            var idEl = document.getElementById("current-img-id");
            var descEl = document.getElementById("current-img-desc");
            var id = idEl ? idEl.value : "";
            var desc = descEl ? descEl.value.trim() : "";
            var img = uploadedImages.find(function (i) { return i.id === id; });
            if (img) img.desc = desc;
            if (overlay) overlay.classList.remove("open");
            renderImageGallery();
        });
    }
});