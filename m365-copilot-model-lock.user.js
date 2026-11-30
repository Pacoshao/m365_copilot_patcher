// ==UserScript==
// @name         M365 Copilot 锁定模型
// @namespace    https://github.com/Pacoshao/m365-copilot-patcher-next
// @version      4.0.0
// @description  让 Microsoft 365 Copilot 始终使用你选定的模型：在页面收到服务端数据时就改写，刷新、新建聊天、切换会话都不会回到「自动」
// @author       Pacoshao
// @match        https://m365.cloud.microsoft/*
// @match        https://copilot.cloud.microsoft/*
// @run-at       document-start
// @grant        none
// @license      MIT
// ==/UserScript==

/*
 * 这个脚本不模拟任何点击
 * ------------------------------------------------------------------
 * 站点把「当前模型」放在服务端流式返回的 store 快照里
 * （POST /_serverFn/<hash>，正文是压缩过的表格流，不是 JSON）。
 * 页面拿到这份数据后才会渲染模型选择器，所以只要在数据到达页面之前
 * 把里面的 defaultModelSelectionId 换掉，界面一开始就是你选的模型。
 *
 * 最重要的一条安全规则
 * ------------------------------------------------------------------
 * 只改写「本站载荷的可选项列表里确实存在」的 id。
 * 如果官方下架了某个模型，旧 id 留在本地会让服务端界面找不到对应项，
 * 结果是**整个模型选择器直接被隐藏**（不是报错，是静悄悄地不渲染）。
 * 所以每次改写前都先用同一份载荷里的 availableModelSelectionOptions 校验，
 * 不在列表里就放弃改写并清掉本地记录——宁可暂时不锁定，也不能把控件弄没。
 *
 * 载荷格式
 * ------------------------------------------------------------------
 * 服务端把对象压成键值表：
 *   {"k":["defaultModelSelectionId","availableModelSelectionOptions",...],
 *    "v":[{"t":1,"s":"Magic"}, {"t":9,"i":174,"a":[ ...可选项... ]}, ...]}
 * 每个可选项又是一张同样的键值表：
 *   {"k":["policyFailureBehavior","id","type","menuItemTitle",...],
 *    "v":[{"t":1,"s":"disable"},{"t":1,"s":"Reasoning"},{"t":1,"s":"item"},
 *         {"t":1,"s":"Think deeper"},...]}
 * 也就是「键名在 k 数组里，值按顺序排在 v 数组里」。
 * 所以要按位置取值，不能做字符串替换——可选项里同样会出现这些 id 字面量。
 *
 * 模型 id 从哪来
 * ------------------------------------------------------------------
 * 不写死任何模型名。锁定目标是「你上一次在菜单里真正点过的那个选项」，
 * 由菜单项的排位/标题映射回官方下发的 id，官方改版自动跟随。
 */

(function () {
    "use strict";

    var W = (typeof unsafeWindow !== "undefined") ? unsafeWindow : window;

    /* ^^^^^^^^^^^^^^^^^^^^^^^^^^ 可调参数 ^^^^^^^^^^^^^^^^^^^^^^^^^^ */
    var OPTIONS = {
        // 记住的模型 id 存这里
        storageKey: "m365CopilotModelLock:v1",

        // 只处理服务端数据接口
        urlRe: /\/_serverFn\//,

        // 载荷里代表「当前模型」的键
        keyName: "defaultModelSelectionId",

        // 可选项对象的键名特征（用来找出本载荷支持哪些 id）
        optionKeyPrefix: '"k":["policyFailureBehavior"',

        // 键值表里字符串值的编码形式
        valuePrefix: '{"t":1,"s":"',

        // 模型选择器按钮的 aria-label 特征（中英文都覆盖）
        selectorRe: /模型选择器|model selector/i,

        // 从 aria-label 里剥掉的后缀，剩下的就是显示名
        suffixRe: /[\u3001,\uFF0C]?\s*(模型选择器|model selector)\s*$/i,

        // 用户点完菜单项之后，暂停改写这么久，让站点自己的改动先生效
        pickWindowMs: 8000,

        debug: false
    };
    /* vvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvv */

    var TAG = "[Copilot锁定模型]";

    var state = {
        responses: 0,      // 处理过的响应数
        tables: 0,         // 命中键值表次数
        rewritten: 0,      // 成功改写的格子数
        optionIds: 0,      // 最近一次载荷里识别到的可选项数量
        learned: null,     // 载荷里看到的站点默认值
        locked: null,      // 当前生效的锁定 id
        staleCleared: 0,   // 因为官方下线而被清掉的旧目标次数
        lastOriginal: null,
        pickAt: 0,         // 上一次「用户亲手点菜单项」的时间
        bypassUntil: 0,    // 在这个时刻之前不改写载荷
        lastError: null
    };

    function log() {
        if (!OPTIONS.debug) { return; }
        try {
            var a = Array.prototype.slice.call(arguments);
            a.unshift(TAG);
            console.log.apply(console, a);
        } catch (e) { /* ignore */ }
    }

    function norm(s) {
        return String(s == null ? "" : s).replace(/\s+/g, " ").trim();
    }

    /* ---------------------- 锁定目标存取 ---------------------- */

    function loadLock() {
        try {
            var v = W.localStorage.getItem(OPTIONS.storageKey);
            return (v && typeof v === "string") ? v : null;
        } catch (e) { return null; }
    }

    function saveLock(id) {
        try { W.localStorage.setItem(OPTIONS.storageKey, String(id)); } catch (e) { /* ignore */ }
    }

    function clearLock() {
        state.locked = null;
        try { W.localStorage.removeItem(OPTIONS.storageKey); } catch (e) { /* ignore */ }
    }

    /* ---------------------- 载荷取值 ---------------------- */

    // 在键值表里找到 defaultModelSelectionId，取它对应的值格子
    function findValueSpan(text, from) {
        var k = text.indexOf('"k":["' + OPTIONS.keyName + '"', from);
        if (k === -1) { return null; }

        var v = text.indexOf('"v":[', k);
        if (v === -1) { return null; }

        // 第一个值就是 defaultModelSelectionId 的值（字符串编码）
        var s = text.indexOf(OPTIONS.valuePrefix, v);
        if (s === -1) { return null; }

        var a = s + OPTIONS.valuePrefix.length;
        var e = text.indexOf('"', a);
        if (e === -1) { return null; }

        return { start: a, end: e, current: text.slice(a, e) };
    }

    // 这份载荷到底支持哪些模型 id。
    // 每个可选项是 {"k":["policyFailureBehavior","id","type","menuItemTitle",...],
    //              "v":[{"t":1,"s":"disable"},{"t":1,"s":"<id>"},{"t":1,"s":"item"},...]}
    // 也就是 v 数组的第二个字符串就是 id。
    function collectOptionIds(text) {
        var ids = {};
        var count = 0;
        var idx = 0;

        for (var guard = 0; guard < 512; guard++) {
            var k = text.indexOf(OPTIONS.optionKeyPrefix, idx);
            if (k === -1) { break; }

            var v = text.indexOf('"v":[', k);
            if (v === -1) { break; }

            var first = text.indexOf(OPTIONS.valuePrefix, v);
            if (first === -1) { break; }

            var endOfFirst = text.indexOf('"', first + OPTIONS.valuePrefix.length);
            if (endOfFirst === -1) { break; }

            var second = text.indexOf(OPTIONS.valuePrefix, endOfFirst);
            if (second === -1) { break; }

            var a = second + OPTIONS.valuePrefix.length;
            var e = text.indexOf('"', a);
            if (e === -1) { break; }

            var id = text.slice(a, e);
            if (id) { ids[id] = true; count++; }
            idx = e;
        }

        state.optionIds = count;
        return ids;
    }

    /* ---------------------- 载荷改写 ---------------------- */

    function rewrite(text) {
        if (!text || text.indexOf(OPTIONS.keyName) === -1) { return text; }

        // 用户刚换过模型：这段时间原样放行，让站点把用户的改动做完整
        if (state.bypassUntil && Date.now() < state.bypassUntil) { return text; }

        var target = state.locked;

        // 没有锁定目标就没必要动数据
        if (!target) {
            var probe = findValueSpan(text, 0);
            if (probe) { state.learned = probe.current; state.lastOriginal = probe.current; }
            return text;
        }

        // 关键安全校验：目标 id 必须在这份载荷的可选项里
        var valid = collectOptionIds(text);
        if (!valid[target]) {
            // 官方下架了这个模型（或者本地记录已经失效）。
            // 继续写进去会让服务端界面找不到对应项，整个选择器被隐藏。
            // 宁可放弃锁定，也要保住控件。
            state.staleCleared++;
            clearLock();
            var any = null;
            for (var key in valid) { if (Object.prototype.hasOwnProperty.call(valid, key)) { any = key; break; } }
            log("锁定目标 " + target + " 已不在官方列表里，已放弃锁定");
            if (any) { state.lastOriginal = any; }
            return text;
        }

        var out = "";
        var i = 0;
        var touches = 0;
        var seen = null;

        for (var guard = 0; guard < 64; guard++) {
            var span = findValueSpan(text, i);
            if (!span) { break; }

            state.tables++;
            if (seen === null) { seen = span.current; }

            out += text.slice(i, span.start) + target;
            i = span.end;
            if (span.current !== target) { touches++; }
        }

        out += text.slice(i);

        if (seen !== null) {
            state.lastOriginal = seen;
            state.learned = seen;
        }
        if (touches) {
            state.rewritten += touches;
            log("已锁定模型：" + target + "（改写 " + touches + " 处）");
        }
        return out;
    }

    /* ---------------------- 钩住响应 ---------------------- */

    function wrap(res) {
        if (!res) { return res; }

        var url = "";
        try { url = res.url || ""; } catch (e) { /* ignore */ }

        var isTarget = false;
        try { isTarget = OPTIONS.urlRe.test(url) || OPTIONS.urlRe.test(String(res.__m365url || "")); } catch (e) { /* ignore */ }
        if (!isTarget) { return res; }

        state.responses++;

        var p;
        try { p = res.clone().text(); } catch (e) { return res; }

        return p.then(function (text) {
            var patched;
            try {
                patched = rewrite(text);
            } catch (e) {
                state.lastError = String(e);
                return res;
            }
            if (patched === text) { return res; }

            try {
                var h = new Headers(res.headers);
                h.delete("content-length");
                h.delete("content-encoding");
                return new Response(patched, {
                    status: res.status,
                    statusText: res.statusText,
                    headers: h
                });
            } catch (e) {
                state.lastError = String(e);
                return res;
            }
        }, function () { return res; });
    }

    function hookFetch() {
        var orig = W.fetch;
        if (typeof orig !== "function" || orig.__m365Locked) { return; }

        var wrapped = function () {
            var res = orig.apply(this, arguments);
            try {
                return res.then(function (r) { return wrap(r); });
            } catch (e) { return res; }
        };
        wrapped.__m365Locked = true;
        W.fetch = wrapped;
    }

    function hookXhr() {
        var proto = W.XMLHttpRequest && W.XMLHttpRequest.prototype;
        if (!proto || proto.send.__m365Locked) { return; }

        var origSend = proto.send;
        var patched = function () {
            var xhr = this;
            try {
                xhr.addEventListener("readystatechange", function () {
                    if (xhr.readyState !== 4) { return; }
                    try {
                        var url = xhr.responseURL || "";
                        if (!OPTIONS.urlRe.test(url)) { return; }
                        if (xhr.responseType && xhr.responseType !== "text") { return; }
                        var text = xhr.responseText;
                        if (!text || text.indexOf(OPTIONS.keyName) === -1) { return; }
                        state.responses++;
                        var fixed = rewrite(text);
                        if (fixed === text) { return; }
                        Object.defineProperty(xhr, "responseText", { configurable: true, get: function () { return fixed; } });
                        Object.defineProperty(xhr, "response", { configurable: true, get: function () { return fixed; } });
                    } catch (e) { state.lastError = String(e); }
                });
            } catch (e) { /* ignore */ }
            return origSend.apply(this, arguments);
        };
        patched.__m365Locked = true;
        proto.send = patched;
    }

    /* ---------------------- 读取站点当前的可选项 ---------------------- */

    function getStore() {
        try {
            var router = W.__TSR_ROUTER__;
            if (!router || !router.state) { return null; }
            var matches = router.state.matches || [];
            for (var i = 0; i < matches.length; i++) {
                var ctx = matches[i] && matches[i].context;
                if (ctx && ctx.store && typeof ctx.store.getState === "function") { return ctx.store; }
            }
        } catch (e) { /* ignore */ }
        return null;
    }

    // 返回 [{id, title, short}]，顺序与菜单里的顺序一致
    function readOptions() {
        try {
            var store = getStore();
            if (!store) { return null; }
            var s = store.getState();
            var owners = ["bizchatAsAgentGpt", "bizchatAsAgentGptWebTab"];

            for (var j = 0; j < owners.length; j++) {
                var holder = s[owners[j]];
                var md = holder && holder.clientPreferences && holder.clientPreferences.modelSelectorMetadata;
                if (!md) { continue; }

                var raw = md.availableModelSelectionOptions;
                if (typeof raw === "string") { raw = JSON.parse(raw); }
                if (!Array.isArray(raw)) { continue; }

                var flat = [];
                (function walk(arr) {
                    for (var k = 0; k < arr.length; k++) {
                        var item = arr[k];
                        if (!item) { continue; }
                        if (Array.isArray(item.itemGroup)) { walk(item.itemGroup); continue; }
                        if (item.id) {
                            flat.push({
                                id: item.id,
                                title: item.menuItemTitle || item.id,
                                short: item.shortTitle || null
                            });
                        }
                    }
                })(raw);

                if (flat.length) { return flat; }
            }
        } catch (e) { /* ignore */ }
        return null;
    }

    // 载荷改写只影响「下一次」取到的那份数据；已经解析进 store 的默认值还是旧值，
    // 而选择器组件重新挂载时会再从 store 读默认值，把模型顶回去。
    function syncStoreDefault(id) {
        try {
            var store = getStore();
            if (!store || typeof store.setState !== "function") { return false; }

            var s = store.getState();
            var owners = ["bizchatAsAgentGpt", "bizchatAsAgentGptWebTab"];
            var patch = {};

            for (var j = 0; j < owners.length; j++) {
                var holder = s[owners[j]];
                var md = holder && holder.clientPreferences && holder.clientPreferences.modelSelectorMetadata;
                if (!md) { continue; }
                if (md.defaultModelSelectionId === id) { continue; }

                var cp = JSON.parse(JSON.stringify(holder.clientPreferences));
                cp.modelSelectorMetadata.defaultModelSelectionId = id;

                var next = {};
                for (var k in holder) {
                    if (Object.prototype.hasOwnProperty.call(holder, k)) { next[k] = holder[k]; }
                }
                next.clientPreferences = cp;
                patch[owners[j]] = next;
            }

            if (!Object.keys(patch).length) { return false; }
            store.setState(patch);
            return true;
        } catch (e) { state.lastError = String(e); return false; }
    }

    /* ---------------------- 学习用户的选择 ---------------------- */

    // 菜单项文本 = menuItemTitle + menuItemDescription，所以用前缀匹配标题。
    // 现在的载荷里 shortTitle 可能为空，标题可能被本地化，
    // 所以再做一层「按菜单顺序对位」的兜底。
    function resolvePickedId(text, index, options) {
        if (!options) { return null; }
        var t = norm(text);
        var i;

        for (i = 0; i < options.length; i++) {
            var title = norm(options[i].title);
            if (title && t.indexOf(title) === 0) { return options[i].id; }
        }
        for (i = 0; i < options.length; i++) {
            var short = norm(options[i].short);
            if (short && t.indexOf(short) === 0) { return options[i].id; }
        }
        if (typeof index === "number" && index >= 0 && index < options.length) {
            return options[index].id;
        }
        return null;
    }

    // 只有「用户在菜单里点了某个模型」才算换锁定目标。
    // 站点自己在新建聊天 / 重开会话时把选择器重置成「自动」，
    // 那一步没有任何菜单点击，所以永远不会被误判。
    function listenPicks() {
        try {
            document.addEventListener("click", function (ev) {
                var t = ev && ev.target;
                if (!t || typeof t.closest !== "function") { return; }

                var item = t.closest('[role="menuitemradio"]');
                if (!item) { return; }

                // 菜单关掉之前先把文本和位置取下来
                var text = item.innerText || item.textContent || "";
                var list = document.querySelectorAll('[role="menuitemradio"]');
                var index = -1;
                for (var i = 0; i < list.length; i++) {
                    if (list[i] === item) { index = i; break; }
                }

                var id = resolvePickedId(text, index, readOptions());
                if (!id) { return; }

                state.pickAt = Date.now();
                state.bypassUntil = state.pickAt + OPTIONS.pickWindowMs;

                if (id === state.locked) { return; }

                state.locked = id;
                saveLock(id);
                // store 里的旧默认值也要改，否则重新挂载时会被顶回去
                syncStoreDefault(id);
                log("锁定目标跟随用户换成了 " + norm(text).slice(0, 24) + "（" + id + "）");
            }, true);
        } catch (e) { /* ignore */ }
    }

    /* ---------------------- 启动 ---------------------- */

    function boot() {
        state.locked = loadLock();
        hookFetch();
        hookXhr();
        listenPicks();

        try {
            W.__M365ModelLock = {
                version: "4.0.0",
                options: OPTIONS,
                state: state,
                // 手动指定要锁定的模型 id
                lock: function (id) {
                    if (!id) { return null; }
                    state.locked = String(id);
                    saveLock(state.locked);
                    log("锁定目标已设为 " + state.locked + "，刷新后生效");
                    return state.locked;
                },
                unlock: function () {
                    clearLock();
                    return true;
                },
                current: function () { return state.locked || state.learned; },
                options_now: function () { return readOptions(); }
            };
        } catch (e) { /* ignore */ }

        log("已启动，锁定目标：" + (state.locked || "（未设置）"));
    }

    boot();
})();
