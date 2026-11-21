// ==UserScript==
// @name         M365 Copilot 锁定模型
// @namespace    https://github.com/Pacoshao/m365-copilot-patcher-next
// @version      3.0.0
// @description  让 Microsoft 365 Copilot 始终使用你指定的模型：在页面收到服务端数据时就改写掉，刷新、新建聊天、切换会话都不会回到「自动」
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
 * 为什么这样最稳
 * ------------------------------------------------------------------
 * 新建聊天 / 切换会话 / 刷新，本质都是重新取一份 store 快照。
 * 之前「记住上次选择」的做法要等界面渲染完再点回去，慢一步就会闪现「自动」，
 * 而且站点自己重置时还会把偏好写脏。直接在数据层改写没有这些时序问题，
 * 也不会和用户抢点击。
 *
 * 载荷格式
 * ------------------------------------------------------------------
 * 服务端把对象压成键值表：
 *   {"t":10,"p":{"k":["defaultModelSelectionId","availableModelSelectionOptions",...],
 *                "v":[{"t":1,"s":"Magic"}, ...]}}
 * 也就是"键名在 k 数组里，值按顺序排在 v 数组里"。所以要按顺序把
 * defaultModelSelectionId 对应的那一格换掉，不能简单做字符串替换。
 *
 * 模型 id 从哪来
 * ------------------------------------------------------------------
 * 不写死任何模型名。脚本记录的是「用户当前实际选中的那个 id」，
 * 从同一份载荷的 availableModelSelectionOptions 里读，官方改版自动跟随。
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

        // 用户点完菜单项之后，暂停改写这么久，让站点自己的改动先生效，
        // 我们在这段时间里把新选择学下来，不跟用户抢。
        pickWindowMs: 6000,

        // 显示名连续几次采样都一样，才认为用户真的换了（避免过渡态误判）
        stableSamples: 3,

        // 模型选择器按钮的 aria-label 特征（中英文都覆盖）
        selectorRe: /模型选择器|model selector/i,

        // 从 aria-label 里剥掉的后缀，剩下的就是显示名
        suffixRe: /[\u3001,\uFF0C]?\s*(模型选择器|model selector)\s*$/i,

        // 载荷里代表「当前模型」的键
        keyName: "defaultModelSelectionId",

        // 键值表里字符串值的编码形式
        valuePrefix: '{"t":1,"s":"',

        debug: false
    };
    /* vvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvv */

    var TAG = "[Copilot锁定模型]";

    var state = {
        responses: 0,     // 处理过的响应数
        tables: 0,        // 命中键值表次数
        rewritten: 0,     // 改写次数
        learned: null,    // 从载荷里学到的当前模型 id
        locked: null,     // 当前生效的锁定 id
        lastOriginal: null,
        lastLabel: null,  // 上一次看到的显示名
        pickAt: 0,        // 上一次「用户亲手点菜单项」的时间
        bypassUntil: 0,   // 在这个时刻之前不改写载荷
        stable: 0,        // 连续相同显示名的采样次数
        error: null
    };

    function log() {
        if (!OPTIONS.debug) { return; }
        try {
            var a = Array.prototype.slice.call(arguments);
            a.unshift(TAG);
            console.log.apply(console, a);
        } catch (e) { /* ignore */ }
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

    /* ---------------------- 载荷改写 ---------------------- */

    // 在键值表里找到 defaultModelSelectionId，取它对应的值格子
    function findValueSpan(text, from) {
        var k = text.indexOf('"k":["' + OPTIONS.keyName + '"', from);
        if (k === -1) { return null; }

        // 键所在的对象，其后一定跟着 "v":[ ... ]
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

    function rewrite(text) {
        if (!text || text.indexOf(OPTIONS.keyName) === -1) { return text; }

        // 用户刚换过模型：这段时间原样放行，让站点把用户的改动做完整，
        // 否则脚本会立刻把用户的选择改回旧的锁定目标。
        if (state.bypassUntil && Date.now() < state.bypassUntil) {
            return text;
        }

        var target = state.locked;
        var out = "";
        var i = 0;
        var touches = 0;
        var seen = null;

        for (var guard = 0; guard < 64; guard++) {
            var span = findValueSpan(text, i);
            if (!span) { break; }

            state.tables++;
            if (seen === null) { seen = span.current; }

            // 没有指定目标时，先学会站点当前用的是哪个
            if (!target) {
                state.learned = span.current;
                out += text.slice(i, span.end);
                i = span.end;
                continue;
            }

            out += text.slice(i, span.start) + target;
            i = span.end;
            if (span.current !== target) { touches++; }
        }

        out += text.slice(i);

        if (seen !== null) { state.lastOriginal = seen; }
        if (touches) {
            state.rewritten += touches;
            log("已锁定模型：" + target + "（改写 " + touches + " 处）");
        }
        return out;
    }

    /* ---------------------- 钩住响应 ---------------------- */

    function wrap(res) {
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
                state.error = String(e);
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
                state.error = String(e);
                return res;
            }
        }, function () { return res; });
    }

    function hookFetch() {
        var orig = W.fetch;
        if (typeof orig !== "function" || orig.__m365Locked) { return; }

        var wrapped = function (input, init) {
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
                        // 直接替换实例上的响应，避免二次请求
                        Object.defineProperty(xhr, "responseText", { configurable: true, get: function () { return fixed; } });
                        Object.defineProperty(xhr, "response", { configurable: true, get: function () { return fixed; } });
                    } catch (e) { state.error = String(e); }
                });
            } catch (e) { /* ignore */ }
            return origSend.apply(this, arguments);
        };
        patched.__m365Locked = true;
        proto.send = patched;
    }

    /* ---------------------- 学习用户的选择 ---------------------- */

    // 站点把可选项（id + 显示名）放在 store 里，用户换模型时界面上的名字会变。
    // 把「显示名」映射回「id」，记成新的锁定目标，脚本就跟着用户走，
    // 而不是把用户按在旧模型上。
    function readOptions() {
        try {
            var router = W.__TSR_ROUTER__;
            if (!router || !router.state) { return null; }
            var matches = router.state.matches || [];
            var store = null;
            for (var i = 0; i < matches.length; i++) {
                var ctx = matches[i] && matches[i].context;
                if (ctx && ctx.store && typeof ctx.store.getState === "function") { store = ctx.store; break; }
            }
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
                                short: item.shortTitle || item.menuItemTitle || item.id
                            });
                        }
                    }
                })(raw);
                if (flat.length) { return flat; }
            }
        } catch (e) { /* ignore */ }
        return null;
    }

    function currentLabel() {
        try {
            var btns = document.querySelectorAll("button[aria-label]");
            for (var i = 0; i < btns.length; i++) {
                var al = btns[i].getAttribute("aria-label") || "";
                if (!OPTIONS.selectorRe.test(al)) { continue; }
                return String(al.replace(OPTIONS.suffixRe, "")).replace(/s+/g, " ").trim();
            }
        } catch (e) { /* ignore */ }
        return null;
    }

    // 载荷改写只影响「下一次」取到的那份数据；已经解析进 store 的元数据还是旧值，
    // 而新建聊天时选择器组件会重新从 store 里读默认值。
    // 所以学到新目标后，要把 store 里的默认值一起改掉，否则会被旧值顶回来。
    function syncStoreDefault(id) {
        try {
            var router = W.__TSR_ROUTER__;
            if (!router || !router.state) { return false; }
            var matches = router.state.matches || [];
            var store = null;
            for (var i = 0; i < matches.length; i++) {
                var ctx = matches[i] && matches[i].context;
                if (ctx && ctx.store && typeof ctx.store.getState === "function") { store = ctx.store; break; }
            }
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
                for (var k in holder) { if (Object.prototype.hasOwnProperty.call(holder, k)) { next[k] = holder[k]; } }
                next.clientPreferences = cp;
                patch[owners[j]] = next;
            }
            if (!Object.keys(patch).length) { return false; }
            store.setState(patch);
            return true;
        } catch (e) { state.error = String(e); return false; }
    }

    function labelToId(label, options) {
        var t = String(label || "").trim();
        if (!t || !options) { return null; }
        var i;
        for (i = 0; i < options.length; i++) {
            if (String(options[i].short).trim() === t) { return options[i].id; }
        }
        for (i = 0; i < options.length; i++) {
            if (String(options[i].title).trim() === t) { return options[i].id; }
        }
        return null;
    }

    // 用户在菜单里点了某个模型，才算换目标。
    // 站点自己在新建聊天 / 重开会话时把选择器重置成「自动」，
    // 那种变化没有菜单点击，不能跟着改，否则锁定目标会被冲掉。
    function listenPicks() {
        try {
            document.addEventListener("click", function (ev) {
                var t = ev && ev.target;
                if (!t || typeof t.closest !== "function") { return; }
                if (!t.closest('[role="menuitemradio"]')) { return; }
                state.pickAt = Date.now();
                state.bypassUntil = state.pickAt + OPTIONS.pickWindowMs;
                state.stable = 0;
                state.lastLabel = null;
            }, true);
        } catch (e) { /* ignore */ }
    }

    // 用户换模型时按钮文字要过一会儿才刷新，而且中间可能闪过过渡值，
    // 所以要求连续几次采样都一样，才把新选择学成锁定目标。
    function observeSelection() {
        if (!state.pickAt) { return; }
        if (Date.now() - state.pickAt > OPTIONS.pickWindowMs) { state.stable = 0; return; }

        var label = currentLabel();
        if (!label) { return; }

        if (label === state.lastLabel) { state.stable++; } else { state.lastLabel = label; state.stable = 1; }
        if (state.stable < OPTIONS.stableSamples) { return; }

        var options = readOptions();
        if (!options) { return; }

        var id = labelToId(label, options);
        if (!id) { return; }
        if (id === state.locked) { return; }

        state.locked = id;
        saveLock(id);
        // 把已经进到 store 的旧默认值也改掉，否则新建聊天又会被它顶回旧模型
        syncStoreDefault(id);
        log("锁定目标跟随用户换成了 " + label + "（" + id + "）");
    }

    /* ---------------------- 启动 ---------------------- */

    function boot() {
        state.locked = loadLock();
        hookFetch();
        hookXhr();
        listenPicks();
        try { setInterval(observeSelection, 400); } catch (e) { /* ignore */ }

        try {
            W.__M365ModelLock = {
                version: "3.0.0",
                options: OPTIONS,
                state: state,
                // 手动指定要锁定的模型 id（例如 Reasoning / Gpt_5_6_Reasoning / Chat / Magic）
                lock: function (id) {
                    if (!id) { return null; }
                    state.locked = String(id);
                    saveLock(state.locked);
                    log("锁定目标已设为 " + state.locked + "，刷新后生效");
                    return state.locked;
                },
                unlock: function () {
                    state.locked = null;
                    try { W.localStorage.removeItem(OPTIONS.storageKey); } catch (e) { /* ignore */ }
                    return true;
                },
                current: function () { return state.locked || state.learned; }
            };
        } catch (e) { /* ignore */ }

        log("已启动，锁定目标：" + (state.locked || "（未设置）"));
    }

    boot();
})();
