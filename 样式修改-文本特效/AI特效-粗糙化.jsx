#include "../Library/KTUlib.jsx"
/**
 * AI 粗糙化特效（页面级快速版）
 *
 * 性能改造要点：
 * 1. 不再遍历 layer.pageItems（全文档对象）再按页筛选，只访问 page.pageItems；
 * 2. 图层与页面顶层对象用 everyItem() 批量隐藏，替代逐元素 DOM 写；
 * 3. 可见性状态直接保存对象引用，恢复时按引用写回，替代 O(N²) 的 getByID 查找；
 * 4. 处理期间关闭屏幕重绘，导出前后恢复 pageRange / enableRedraw；
 * 5. BridgeTalk 改为带超时的同步等待，替代 sleepWithEvents 空转 3 秒；
 * 6. 粗糙化幅度与细节按选中文本字号动态计算，字号越大效果越强。
 */

var AI_ROUGHEN_BRIDGE_TIMEOUT = 120000; // 等待 Illustrator 处理完成的最长时间（毫秒）

// 粗糙化参数基准：以基准字号为锚点，字号越大幅度与细节同步提高
var ROUGHEN_REF_FONT_SIZE = 10;   // 基准字号（pt）
var ROUGHEN_REF_AMOUNT = 0.15;    // 基准粗糙化大小（%），保持旧版在 10pt 下的效果
var ROUGHEN_REF_DETAIL = 50;      // 基准细节（每英寸段数）
var ROUGHEN_AMOUNT_MIN = 0.05;
var ROUGHEN_AMOUNT_MAX = 2.0;
var ROUGHEN_DETAIL_MIN = 20;
var ROUGHEN_DETAIL_MAX = 500;

/**
 * 主函数：实现 AI 粗糙化效果
 */
function aiRoughenEffect() {
    var doc = app.activeDocument;
    var saved = null;
    var tempFrame = null;
    var oldRedraw = app.scriptPreferences.enableRedraw;
    var oldPageRange = app.pdfExportPreferences.pageRange;
    var t0 = new Date().getTime();

    try {
        // 检查是否有选中的文本框
        if (app.selection.length === 0) {
            alert("请先选中一个文本框");
            return;
        }

        // 检查文档是否已保存
        if (doc.fullName == null || doc.fullName.toString() === "") {
            alert("请先保存文档");
            return;
        }

        // 验证选中的对象是否都是文本框
        var textFrames = [];
        for (var i = 0; i < app.selection.length; i++) {
            if (app.selection[i] instanceof TextFrame) {
                textFrames.push(app.selection[i]);
            }
        }

        if (textFrames.length === 0) {
            alert("请先选中一个文本框");
            return;
        }
        if (textFrames.length > 1) {
            alert("只选择一个文本框！");
            return;
        }

        var frame = textFrames[0];
        var page = frame.parentPage;
        if (!page) {
            alert("无法确定文本框所在页面");
            return;
        }

        // 批量隐藏/恢复期间关闭重绘，避免大文档反复刷新画布
        app.scriptPreferences.enableRedraw = false;

        // 只采集图层与当前页对象的可见状态；其他页的对象完全不触碰
        saved = captureVisibility(doc, page);
        hideForPageExport(doc, page, frame);
        $.writeln("[AI粗糙化] 隐藏阶段 " + (new Date().getTime() - t0) + " ms");

        // 处理选中的文本框（只导出该页）
        tempFrame = processTextFrame(frame, doc.filePath, 0);
        $.writeln("[AI粗糙化] 总耗时 " + (new Date().getTime() - t0) + " ms");

    } catch (err) {
        alert("发生错误，请先保存文件！ \n" + err.description);
    } finally {
        // 无论成功或出错，都必须还原可见性与环境设置
        try {
            if (saved) {
                restoreVisibility(saved, tempFrame);
            } else if (tempFrame && tempFrame.isValid) {
                tempFrame.visible = false;
            }
        } catch (e) {}
        try { app.pdfExportPreferences.pageRange = oldPageRange; } catch (e) {}
        try { app.scriptPreferences.enableRedraw = oldRedraw; } catch (e) {}
    }
}

/**
 * 采集图层与目标页顶层对象的可见性（不遍历任何 layer.pageItems）
 */
function captureVisibility(doc, page) {
    var layers = doc.layers;
    var layerVis = toBoolArray(layers.everyItem().visible, layers.length);
    var layerRefs = [];
    for (var i = 0; i < layers.length; i++) layerRefs.push(layers[i]);

    var items = page.pageItems;
    var itemVis = toBoolArray(items.everyItem().visible, items.length);
    var itemRefs = [];
    for (var j = 0; j < items.length; j++) itemRefs.push(items[j]);

    return {
        layerRefs: layerRefs,
        layerVis: layerVis,
        itemRefs: itemRefs,
        itemVis: itemVis
    };
}

/**
 * everyItem().visible 在部分版本可能返回单个布尔值，统一规范成数组
 */
function toBoolArray(value, count) {
    if (value instanceof Array) return value;
    var arr = [];
    for (var i = 0; i < count; i++) arr.push(value);
    return arr;
}

/**
 * 批量隐藏：图层一次写、页面顶层对象一次写，只重新显示选中的文本框
 * 说明：图层可见性是文档级属性，仅在单页导出期间临时切换并立即还原；
 *       其他页的对象数量、层级与可见状态全程不变。
 */
function hideForPageExport(doc, page, frame) {
    var layerA = frame.itemLayer;
    setCollectionVisible(doc.layers, false);
    if (layerA) {
        try { layerA.visible = true; } catch (e) {}
    }
    setCollectionVisible(page.pageItems, false, null);
    // 若文本框位于编组内部，需连同各级父编组一起显示，否则仍会被父级隐藏
    showItemAncestors(frame);
}

/**
 * 显示对象及其所有父级 PageItem（编组）
 */
function showItemAncestors(item) {
    var cur = item;
    while (cur && cur instanceof PageItem) {
        try { cur.visible = true; } catch (e) {}
        cur = cur.parent;
    }
}

/**
 * 对集合做一次批量可见性赋值；若当前版本不支持则退回逐项写
 */
function setCollectionVisible(collection, visible) {
    try {
        collection.everyItem().visible = visible;
    } catch (e) {
        for (var i = 0; i < collection.length; i++) {
            try { collection[i].visible = visible; } catch (ee) {}
        }
    }
}

/**
 * 按对象引用直接还原可见性，最后确保临时副本保持隐藏
 */
function restoreVisibility(saved, tempFrame) {
    for (var i = 0; i < saved.layerRefs.length; i++) {
        try {
            if (saved.layerRefs[i].isValid) saved.layerRefs[i].visible = saved.layerVis[i];
        } catch (e) {}
    }
    for (var j = 0; j < saved.itemRefs.length; j++) {
        try {
            if (saved.itemRefs[j].isValid) saved.itemRefs[j].visible = saved.itemVis[j];
        } catch (e) {}
    }
    if (tempFrame && tempFrame.isValid) {
        try { tempFrame.visible = false; } catch (e) {}
    }
}

/**
 * 读取文本框字号（pt）：按字符批量读取并取最大值，兼容混合字号与异常返回值
 */
function getFrameFontSize(frame) {
    var sizes = [];
    try {
        var text = frame.texts[0];
        if (text && text.characters && text.characters.length > 0) {
            sizes = toNumArray(text.characters.everyItem().pointSize, text.characters.length);
        }
    } catch (e) {}

    var maxSize = 0;
    for (var i = 0; i < sizes.length; i++) {
        if (sizes[i] > maxSize) maxSize = sizes[i];
    }

    if (maxSize <= 0) {
        try {
            var storySize = Number(frame.parentStory.pointSize);
            if (storySize > 0) maxSize = storySize;
        } catch (e) {}
    }
    // 与 KTUlib.getFontSize 的默认字号一致
    return maxSize > 0 ? maxSize : 12;
}

/**
 * 将 everyItem().pointSize 的结果规范成数值数组（混合字号枚举会转成 NaN，后续被忽略）
 */
function toNumArray(value, count) {
    var arr = [];
    if (value instanceof Array) {
        for (var i = 0; i < value.length; i++) arr.push(Number(value[i]));
    } else {
        var n = Number(value);
        for (var j = 0; j < count; j++) arr.push(n);
    }
    return arr;
}

function clamp(value, min, max) {
    return Math.max(min, Math.min(max, value));
}

/**
 * 由字号计算粗糙化参数：字号越大，粗糙化幅度（%）与细节（段/英寸）越高
 */
function calcRoughenParams(fontSize) {
    var scale = fontSize / ROUGHEN_REF_FONT_SIZE;
    var amount = clamp(ROUGHEN_REF_AMOUNT * scale, ROUGHEN_AMOUNT_MIN, ROUGHEN_AMOUNT_MAX);
    var detail = clamp(ROUGHEN_REF_DETAIL * scale, ROUGHEN_DETAIL_MIN, ROUGHEN_DETAIL_MAX);
    return {
        amount: Math.round(amount * 10000) / 10000,
        detail: Math.round(detail)
    };
}

/**
 * 处理单个文本框
 */
function processTextFrame(frame, folder, index) {
    try {
        // 检查文本框是否有内容
        if (frame.contents == null || frame.contents.toString().length === 0) {
            alert("文本框为空，跳过处理");
            return null;
        }
        if (frame.overflows) {
            frame.fit(FitOptions.FRAME_TO_CONTENT);
        }

        // 获取文本框所在的页面
        var page = frame.parentPage;
        if (!page) {
            alert("无法确定文本框所在页面");
            return null;
        }

        // 提取前5个汉字作为文件名
        var fileName = extractChineseCharacters(frame.contents.toString(), 5);
        if (fileName.length === 0) {
            // 如果没有汉字，使用索引作为文件名
            fileName = "文本框_" + (index + 1);
        }

        // 添加时间戳避免重名
        var timestamp = new Date().getTime();
        var docName = app.activeDocument.name.replace(/\.[^\.]+$/, "");
        fileName = docName + "_" + fileName + "_" + timestamp;

        // 定义文件路径
        var filePath = new File(folder + "/" + fileName + ".ai");

        // 转曲前先读取字号（转曲后原 frame 不可再访问）
        var fontSize = getFrameFontSize(frame);
        var params = calcRoughenParams(fontSize);
        $.writeln("[AI粗糙化] 字号 " + fontSize + " pt -> 大小 " + params.amount + "%, 细节 " + params.detail);

        // 复制一个 frame 的副本，用于保留原始文本框
        var tempFrame = frame.duplicate();
        tempFrame.visible = false;

        // 将文本框内容转曲
        var outlinedGroup = frame.createOutlines();
        // 只导出选中文本框所在的那一页
        exportPageToAI(page, filePath);
        // 删除转曲后的对象
        removeOutlined(outlinedGroup);
        // 调用 Illustrator 进行粗糙化处理
        roughenInIllustrator(filePath, params);
        // 将处理后的 AI 文件置入到文档中
        placeAIFile(page, filePath);
        return tempFrame;
    } catch (err) {
        alert("处理文本框时出错: " + err.description);
        return null;
    }
}

var _cachedPDFPreset = null;

/**
 * 获取并缓存 PDF 导出预设，避免每次重复查找
 */
function getPDFPreset() {
    if (_cachedPDFPreset && _cachedPDFPreset.isValid) return _cachedPDFPreset;
    var presets = app.pdfExportPresets;
    var names = ["高质量打印", "[高质量打印]", "High Quality Print", "[High Quality Print]"];
    for (var i = 0; i < names.length; i++) {
        try {
            var preset = presets.itemByName(names[i]);
            if (preset && preset.isValid) {
                _cachedPDFPreset = preset;
                return preset;
            }
        } catch (e) {}
    }
    _cachedPDFPreset = presets.firstItem();
    return _cachedPDFPreset;
}

/**
 * 导出单页为 PDF（供 Illustrator 打开处理）
 * 使用绝对页序号 documentOffset + 1，避免分节后同名页码导出错页
 */
function exportPageToAI(page, filePath) {
    var oldRange = app.pdfExportPreferences.pageRange;
    try {
        app.pdfExportPreferences.pageRange = String(page.documentOffset + 1);
        app.activeDocument.exportFile(ExportFormat.PDF_TYPE, filePath, false, getPDFPreset());
    } catch (err) {
        throw new Error("导出 PDF 时出错: " + err.description);
    } finally {
        try { app.pdfExportPreferences.pageRange = oldRange; } catch (e) {}
    }
}

/**
 * 对 AI 文件中所有剪切组内的复合路径应用“粗糙化”效果
 * @param {string} filePath - Illustrator 文件路径
 * @param {number} sizePercent - 粗糙化大小（百分比值，例如 1 表示 1%）
 * @param {number} detailPerInch - 每英寸细节数
 * @param {boolean} smooth - 是否使用平滑点（true=平滑，false=尖角）
 */
function illustratorRoughenScript(filePath, sizePercent, detailPerInch) {
    var doc = app.open(new File(filePath));

    function applyEffectToGroup(group) {
        if (group.clipped) {
            for (var j = 0; j < group.compoundPathItems.length; j++) {
                try {
                    LE_Roughen(group.compoundPathItems[j], {
                        amount: sizePercent,              // 大小：百分比
                        absoluteness: 0,        // 相对
                        segmentsPerInch: detailPerInch,    // 细节
                        smoothness: 1           // 平滑
                    });
                } catch (e) {
                    $.writeln("跳过复合路径：" + e);
                }
            }
        }

        // 若组中还有子组，则递归
        for (var k = 0; k < group.groupItems.length; k++) {
            applyEffectToGroup(group.groupItems[k]);
        }
    }

    function LE_Roughen(item, options) {
    try {
        var defaults = {
            amount: 5,
            absoluteness: 0,       /* 0 or false = relative, 1 or true = absolute */
            segmentsPerInch: 10,
            smoothness: 0,         /* 0 = corners, 1 = smooth, 0.5 = halfway, 1.5 = too much? */
            expandAppearance: false
        }
        var o = defaultsObject(item, defaults, options, arguments.callee)
        var xml = '<LiveEffect name="Adobe Roughen"><Dict data="R asiz #1 R size #2 R absoluteness #3 R dtal #4 R roundness #5 "/></LiveEffect>'
            .replace(/#1/, o.amount)
            .replace(/#2/, o.amount)
            .replace(/#3/, Number(o.absoluteness))
            .replace(/#4/, o.segmentsPerInch)
            .replace(/#5/, o.smoothness);
        applyEffect(item, xml, o.expandAppearance);
    } catch (error) {
        alert('LE_Roughen failed: ' + error);
    }
}

    /**
     * 合并默认参数与用户选项
     * @param {Object} defaults - 默认参数
     * @param {Object} [options] - 传入的选项
     * @param {String} [funcName] - 当前函数名（用于报错）
     * @returns {Object} - 合并后的参数对象
     */
    function defaultsObject(item, defaults, options, funcName) {
        try {
            if (!defaults && !options) return {};
            if (!defaults) return options;
            if (!options) return defaults;
            for (var key in options) {
                if (options.hasOwnProperty(key)) {
                    defaults[key] = options[key];
                }
            }
            return defaults;
        } catch (error) {
            throw new Error(funcName + ' failed to parse options object. ' + error);
        }
    }


    /**
     * 对单个或多个 Illustrator 对象应用 LiveEffect
     * @param {(PageItem|Array)} item - 可是单个对象或多个对象数组
     * @param {String} xml - LiveEffect 的 XML 字符串
     * @param {Boolean} [expand=false] - 是否执行“扩展外观”
     */
    function applyEffect(item, xml, expand) {
        if (item == undefined) throw new Error('applyEffect failed: No item provided.');

        // 判断是单个对象还是数组
        var items = [];
        if (item instanceof Array) {
            items = item;
        } else if (item.typename != undefined) {
            items = [item];
        } else {
            throw new Error('applyEffect failed: Unexpected item type.');
        }

        // 对每个项目应用效果
        for (var i = 0; i < items.length; i++) {
            var it = items[i];
            if (!it || !it.applyEffect) continue;
            try {
                it.applyEffect(xml);
                if (expand) app.executeMenuCommand('expandStyle');
            } catch (e) {
                $.writeln('⚠️ applyEffect error on item ' + i + ': ' + e);
            }
        }
    }

    // 遍历所有图层
    if (doc && doc.layers.length > 0) {
        for (var l = 0; l < doc.layers.length; l++) {
            var layer = doc.layers[l];
            for (var g = 0; g < layer.groupItems.length; g++) {
                applyEffectToGroup(layer.groupItems[g]);
            }
        }
    }

    doc.save();
    doc.close();
}

/**
 * 调用 Illustrator 进行粗糙化处理
 */
function roughenInIllustrator(filePath, params) {
    var lastError = "";
    try {
        // 检查 BridgeTalk 是否可用
        if (typeof BridgeTalk === "undefined") {
            alert("BridgeTalk不可用，无法调用Illustrator");
            return false;
        }

        // 检查 Illustrator 是否可用
        if (!BridgeTalk.isRunning("illustrator")) {
            alert("Illustrator未运行，请先启动Illustrator，或启动方式不对请重启Illustrator不要打开任何文件！");
            return false;
        }

        // 获取 illustratorRoughenScript 函数的字符串表示
        var scriptFunction = illustratorRoughenScript.toString();

        // 构造发送给 Illustrator 的完整脚本
        var script =
            "var filePath = '" + filePath.fsName.replace(/\\/g, "\\\\") + "';\n" +
            scriptFunction + "\n" +
            "illustratorRoughenScript(filePath," + params.amount + "," + params.detail + ");\n" +
            "'true';";

        // 创建 BridgeTalk 消息
        var bt = new BridgeTalk();
        bt.target = "illustrator";
        bt.body = script;

        var result = false;
        bt.onResult = function(resObj) {
            result = resObj.body == "true";
        };
        bt.onError = function(errObj) {
            lastError = errObj.body;
            result = false;
        };

        // 带超时的同步等待：处理完立刻返回，不再固定空转 3 秒
        var replied = bt.send(AI_ROUGHEN_BRIDGE_TIMEOUT);
        if (lastError) {
            $.writeln("[AI粗糙化] Illustrator 返回错误: " + lastError);
        }
        return replied && result;
    } catch (err) {
        alert("调用Illustrator处理时出错: " + err.description + "\n将继续执行后续操作");
        return false;
    }
}

// 执行主函数
// 弹出提示框，点击确定才继续，取消退出脚本
var userConfirm = confirm("将仅对选中文本框所在页面做临时隐藏并导出，其他页面内容不会改动。\n即将对选中的文本框应用 AI 粗糙化特效。\n请确保已保存当前文档，并且 Illustrator 已启动且未打开任何文件。\n点击“确定”继续，或“取消”退出脚本。");
if (userConfirm) {
    KTUDoScriptAsUndoable(function() { aiRoughenEffect(); }, "AI粗糙化特效");
} else {
    // 用户取消操作，退出脚本
    alert("操作已取消，脚本退出。");
}
