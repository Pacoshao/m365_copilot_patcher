// ==UserScript==
// @name         M365 Copilot 锁定模型
// @namespace    https://github.com/Pacoshao/m365_copilot-patcher-next
// @version      5.0.0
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
 * 站点把「当前模型」放在服务端返回的 store 快照里。页面拿到这份数据后
 * 才会渲染模型选择器，所以只要在数据交给页面之前把 defaultModelSelectionId
 * 换掉，界面一开始就是你选的模型。
 *
 * 数据来源换过几次（更早是 /_serverFn/ 的压缩表），现在是：
 *   GET/POST /resources/app-shell-action?redirfrom=...
 * 正文就是普通 JSON，里面带：
 *   { "defaultModelSelectionId": "Magic",
 *     "availableModelSelectionOptions": [ {"id":"Magic","menuItemTitle":"自动",...}, ... ] }
 *
 * 最重要的一条安全规则
 * ------------------------------------------------------------------
 * 只改写「这份载荷的可选项列表里确实存在」的 id。
 * 如果官方下架了某个模型，旧 id 留在本地会让前端找不到对应项，
 * 结果是**整个模型选择器直接被隐藏**——不报错，就是静悄悄地不渲染。
 * 所以每次改写前都先校验，不在列表里就放弃改写并清掉本地记录。
 */

(function () {
    "use strict";

    var W = (typeof unsafeWindow !== "undefined") ? unsafeWindow : window;

    /* ^^^^^^^^^^^^^^^^^^^^^^^^^^ 可调参数 ^^^^^^^^^^^^^^^^^^^^^^^^^^ */
    var OPTIONS = {
        // 记住的模型 id 存这里
        storageKey: "m365CopilotModelLock:v1",

        // 携带 store 快照的接口
        urlRe: /app-shell-action/,

        // 载荷里的关键字段
        keyName: "defaultModelSelectionId",
        optionsKey: "availableModelSelectionOptions",

        // 模型选择器按钮的 aria-label 特征（中英文都覆盖）
        selectorRe: /模型选择器|model selector/i,

        // 从 aria-label 里剥掉的后缀，剩下的就是显示名
        suffixRe: /[\u3001,\uFF0C]?\s*(模型选择器|model selector)\s*$/i,

        // 用户点完菜单项之后暂停改写这么久，让站点自己的改动先生效
        pickWindowMs: 8000,

        debug: false
    };
    /* vvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvv */

    var TAG = "[Copilot锁定模型]";

    var state = {
        responses: 0,      // 处理过的响应数
        patched: 0,        // 改写次数
        optionIds: 0,      // 最近一份载荷里的可选项数量
        learned: null,     // 载荷里看到的站点默认值
        locked: null,      // 当前生效的锁定 id
        staleCleared: 0,   // 因为官方下线而被清掉的旧目标次数
        lastOriginal: null,
        lastMeta: null,     // 最近一份载荷里的模型元数据（用于菜单映射）
        pickAt: 0,
        bypassUntil: 0,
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

    /* ---------------------- 载荷改写 ---------------------- */

    // 在任意深度找出所有带「模型元数据」的对象。
    // 同一份载荷里通常有多份拷贝（实测 6 份），UI 读的是哪一份并不固定，
    // 所以必须全部改写，只改第一份会出现「数据改了但界面没变」。
    function collectSelectorMetadata(root) {
        var list = [];
        var seen = new WeakSet();

        function walk(o, depth) {
            if (!o || typeof o !== "object" || depth > 16 || seen.has(o)) { return; }
            seen.add(o);

            if (typeof o[OPTIONS.keyName] === "string" && Array.isArray(o[OPTIONS.optionsKey])) {
                list.push(o);
                // 这一层内部不会有更深的同构对象，但继续走也无害
            }

            var keys;
            try { keys = Object.keys(o); } catch (e) { return; }
            for (var i = 0; i < keys.length; i++) {
                var v;
                try { v = o[keys[i]]; } catch (e) { continue; }
                if (v && typeof v === "object") { walk(v, depth + 1); }
            }
        }

        walk(root, 0);
        return list;
    }

    // 展平可选项（可能带 itemGroup 分组），返回 id 集合与 id→标题
    function flattenOptions(list) {
        var ids = {};
        var titles = {};
        var count = 0;

        (function walk(arr) {
            for (var i = 0; i < arr.length; i++) {
                var it = arr[i];
                if (!it) { continue; }
                if (Array.isArray(it.itemGroup)) { walk(it.itemGroup); continue; }
                if (!it.id) { continue; }
                ids[it.id] = true;
                titles[it.id] = it.menuItemTitle || it.shortTitle || it.id;
                count++;
            }
        })(list);

        state.optionIds = count;
        return { ids: ids, titles: titles };
    }

    function patchPayload(meta) {
        var target = state.locked;

        var flat = flattenOptions(meta[OPTIONS.optionsKey]);
        state.lastOriginal = meta[OPTIONS.keyName];
        // 菜单点击时要用这份可选项把标题映射回 id，留一份引用
        state.lastMeta = meta;

        // 没有锁定目标就不动数据，只记下站点当前值
        if (!target) {
            state.learned = meta[OPTIONS.keyName];
            return false;
        }

        // 关键安全校验：目标 id 必须在这份载荷的可选项里
        if (!flat.ids[target]) {
            state.staleCleared++;
            clearLock();
            log("锁定目标 " + target + " 已不在官方列表里，已放弃锁定");
            return false;
        }

        if (meta[OPTIONS.keyName] === target) { return false; }

        meta[OPTIONS.keyName] = target;
        state.patched++;
        log("已锁定模型：" + target);
        return true;
    }

    function rewriteText(text) {
        if (!text || text.indexOf(OPTIONS.keyName) === -1) { return null; }

        // 用户刚换过模型：原样放行，让站点把用户的改动做完整
        if (state.bypassUntil && Date.now() < state.bypassUntil) { return null; }

        var data;
        try { data = JSON.parse(text); } catch (e) { state.lastError = "json:" + String(e); return null; }

        var metas = collectSelectorMetadata(data);
        if (!metas.length) { return null; }

        var changed = false;
        for (var i = 0; i < metas.length; i++) {
            try {
                if (patchPayload(metas[i])) { changed = true; }
            } catch (e) { state.lastError = String(e); }
        }
        if (!changed) { return null; }

        try { return JSON.stringify(data); } catch (e) { state.lastError = "stringify:" + String(e); return null; }
    }

    /* ---------------------- 钩住响应 ---------------------- */

    function wrap(res) {
        if (!res) { return res; }

        var url = "";
        try { url = res.url || ""; } catch (e) { /* ignore */ }
        if (!OPTIONS.urlRe.test(url)) { return res; }

        state.responses++;

        var p;
        try { p = res.clone().text(); } catch (e) { return res; }

        return p.then(function (text) {
            var patched;
            try { patched = rewriteText(text); } catch (e) { state.lastError = String(e); return res; }
            if (patched === null) { return res; }

            try {
                var h = new Headers(res.headers);
                h.delete("content-length");
                h.delete("content-encoding");
                return new Response(patched, {
                    status: res.status,
                    statusText: res.statusText,
                    headers: h
                });
            } catch (e) { state.lastError = String(e); return res; }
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
                        if (!OPTIONS.urlRe.test(xhr.responseURL || "")) { return; }
                        if (xhr.responseType && xhr.responseType !== "text") { return; }
                        state.responses++;
                        var fixed = rewriteText(xhr.responseText);
                        if (fixed === null) { return; }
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

    /* ---------------------- 学习用户的选择 ---------------------- */

    // 菜单项文本 = menuItemTitle + menuItemDescription，用前缀匹配。
    // 标题可能被本地化，所以再做一层「按菜单顺序对位」的兜底。
    function resolvePickedId(text, index, meta) {
        var flat = flattenOptions(meta[OPTIONS.optionsKey]);
        var order = [];
        for (var id in flat.ids) {
            if (Object.prototype.hasOwnProperty.call(flat.ids, id)) { order.push(id); }
        }

        var t = norm(text);
        var i;
        for (i = 0; i < order.length; i++) {
            var title = norm(flat.titles[order[i]]);
            if (title && t.indexOf(title) === 0) { return order[i]; }
        }
        if (typeof index === "number" && index >= 0 && index < order.length) {
            return order[index];
        }
        return null;
    }

    // 载荷改写只影响「下一次」取到的那份数据，而页面里已经解析好的副本还在用旧值。
    // 新建聊天是站内路由，不会重新请求载荷，所以必须把内存里这些副本也改掉，
    // 否则界面会一直显示上一次锁定的模型。
    function patchLiveCopies(id) {
        var count = 0;
        var seen = new WeakSet();

        function walk(o, depth) {
            if (!o || typeof o !== "object" || depth > 20) { return; }
            if (seen.has(o)) { return; }
            seen.add(o);

            try {
                if (typeof o[OPTIONS.keyName] === "string" && Array.isArray(o[OPTIONS.optionsKey])) {
                    if (o[OPTIONS.keyName] !== id) {
                        o[OPTIONS.keyName] = id;
                        count++;
                    }
                }

            } catch (e) { /* ignore */ }

            var keys;
            try { keys = Object.keys(o); } catch (e) { return; }
            for (var i = 0; i < keys.length; i++) {
                var v;
                try { v = o[keys[i]]; } catch (e) { continue; }
                if (v && typeof v === "object") { walk(v, depth + 1); }
            }
        }

        function fromFiber(el) {
            try {
                var key = null;
                var ks = Object.keys(el);
                for (var i = 0; i < ks.length; i++) {
                    if (ks[i].indexOf("__reactFiber") === 0) { key = ks[i]; break; }
                }
                if (!key) { return; }
                var f = el[key];
                var d = 0;
                while (f && d < 60) {
                    var h = f.memoizedState;
                    var hk = 0;
                    while (h && hk < 60) {
                        try { walk(h.memoizedState, 0); } catch (e) { /* ignore */ }
                        h = h.next; hk++;
                    }
                    try { walk(f.memoizedProps, 0); } catch (e) { /* ignore */ }
                    f = f.return; d++;
                }
            } catch (e) { /* ignore */ }
        }

        // 从模型按钮出发能覆盖到大部分副本，但站点有时把默认值藏在别的子树里，
        // 所以再把整棵 React 树扫一遍（有上限，避免卡顿）。
        try {
            var btns = document.querySelectorAll("button[aria-label]");
            for (var i = 0; i < btns.length; i++) {
                var al = btns[i].getAttribute("aria-label") || "";
                if (OPTIONS.selectorRe.test(al)) { fromFiber(btns[i]); break; }
            }
        } catch (e) { /* ignore */ }

        return count;
    }

    // 用户点完菜单后，组件会在随后几秒内重新挂载并重新读默认值。
    // 这段时间里反复同步内存副本，保证它读到的是新 id。
    function scheduleSweep() {
        var rounds = 0;
        var timer = setInterval(function () {
            rounds++;
            if (!state.locked || rounds > 15) { clearInterval(timer); return; }
            try { patchLiveCopies(state.locked); } catch (e) { state.lastError = String(e); }
        }, 400);
    }

    // 站内跳转（新建聊天 / 切换会话）也会触发重新挂载，
    // 在点击阶段就把副本改好，挂载时读到的就是新 id。
    function listenNavigation() {
        try {
            document.addEventListener("click", function (ev) {
                if (!state.locked) { return; }
                var t = ev && ev.target;
                if (!t || typeof t.closest !== "function") { return; }
                // 菜单项有自己的处理，这里只管导航
                if (t.closest('[role="menuitemradio"]')) { return; }
                try { patchLiveCopies(state.locked); } catch (e) { /* ignore */ }
                scheduleSweep();
            }, true);
        } catch (e) { /* ignore */ }
    }

    // 只有「用户在菜单里点了某个模型」才算换锁定目标。
    // 站点自己在新建聊天 / 重开会话时重置选择器，那一步没有菜单点击，
    // 所以永远不会被误判成用户的选择。
    function listenPicks() {
        try {
            document.addEventListener("click", function (ev) {
                var t = ev && ev.target;
                if (!t || typeof t.closest !== "function") { return; }

                var item = t.closest('[role="menuitemradio"]');
                if (!item) { return; }

                var text = item.innerText || item.textContent || "";
                var list = document.querySelectorAll('[role="menuitemradio"]');
                var index = -1;
                for (var i = 0; i < list.length; i++) {
                    if (list[i] === item) { index = i; break; }
                }

                state.pickAt = Date.now();
                state.bypassUntil = state.pickAt + OPTIONS.pickWindowMs;

                // 从最近一次载荷里找回可选项，把点中的标题映射成 id
                var meta = state.lastMeta;
                if (!meta) { return; }
                var id = resolvePickedId(text, index, meta);
                if (!id || id === state.locked) { return; }

                state.locked = id;
                saveLock(id);

                // 让内存里已经解析好的副本跟上，否则新建聊天会回到上一个模型
                try { patchLiveCopies(id); } catch (e) { state.lastError = String(e); }
                // 站内跳转时组件会重新挂载并重新读一次默认值，
                // 所以点完之后再多扫几轮，确保挂载读到的是新 id
                scheduleSweep();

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
        listenNavigation();

        try {
            W.__M365ModelLock = {
                version: "5.0.0",
                options: OPTIONS,
                state: state,
                lock: function (id) {
                    if (!id) { return null; }
                    state.locked = String(id);
                    saveLock(state.locked);
                    log("锁定目标已设为 " + state.locked + "，刷新后生效");
                    return state.locked;
                },
                unlock: function () { clearLock(); return true; },
                current: function () { return state.locked || state.learned; }
            };
        } catch (e) { /* ignore */ }

        log("已启动，锁定目标：" + (state.locked || "（未设置）"));
    }

    boot();
})();
