// ==UserScript==
// @name         M365 Copilot 公式渲染兜底
// @namespace    https://github.com/Pacoshao/m365_copilot_patcher
// @version      1.0.0
// @description  站点自带的公式渲染失效时，用 CDN 的 KaTeX 把 LaTeX 源码渲染成公式
// @author       Pacoshao
// @match        https://m365.cloud.microsoft/*
// @match        https://copilot.cloud.microsoft/*
// @run-at       document-idle
// @grant        none
// @license      MIT
// ==/UserScript==

/*
 * 这是临时兜底脚本
 * ------------------------------------------------------------------
 * 2026-12 站点发布后，它自己的 KaTeX 懒加载坏了：
 * 代码要加载 170628 / 933828 / 733270 / 879400 / 272049 这几个 chunk，
 * 但发布出去的 chunk 映射表漏了它们，实际请求变成 "<id>.undefined.chunk.js"，
 * 全部 404，控制台报 Loading chunk 170628 failed after 5 retries。
 *
 * 结果就是回复里的公式停在 LaTeX 源码状态：
 *   <pre><code class="language-math">A = \pi r^2</code></pre>
 * 应该被渲染成排版好的公式，却一直是源码。
 *
 * 这个脚本补上这一步：自己从 CDN 载入 KaTeX，把 language-math 块渲染出来。
 * 官方修好之后卸载即可——那时页面里不会再出现 language-math 源码块，
 * 脚本自动什么都不做。
 */

(function () {
    "use strict";

    var W = (typeof unsafeWindow !== "undefined") ? unsafeWindow : window;

    /* ^^^^^^^^^^^^^^^^^^^^^^^^^^ 可调参数 ^^^^^^^^^^^^^^^^^^^^^^^^^^ */
    var OPTIONS = {
        // KaTeX 版本与 CDN，按顺序尝试
        katexVersion: "0.16.11",
        cdns: [
            "https://cdn.jsdelivr.net/npm/katex@%V%/dist/",
            "https://unpkg.com/katex@%V%/dist/",
            "https://cdnjs.cloudflare.com/ajax/libs/katex/%V%/"
        ],

        // 站点输出公式的方式
        mathSelector: "code.language-math",

        // 我们自己渲染出来的节点标记
        markerAttr: "data-m365-katex",

        // DOM 变化后延迟多久扫一次（毫秒）
        scanDelayMs: 250,

        debug: false
    };
    /* vvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvv */

    var TAG = "[Copilot公式兜底]";

    var state = {
        enabled: true,
        katexReady: false,
        base: null,        // 实际用上的 CDN 根地址
        cssOk: false,
        rendered: 0,
        failed: 0,
        skipped: 0,
        scans: 0,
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

    function baseUrlOf(tpl) {
        return tpl.replace("%V%", OPTIONS.katexVersion);
    }

    /* ---------------------- 载入 KaTeX ---------------------- */

    // 样式优先用 fetch 拿文本再注入 <style>：
    // 有些情况下 <link> 的 onload 不触发，但 fetch 是通的。
    function loadCss(base) {
        var href = base + "katex.min.css";
        return fetch(href, { credentials: "omit" })
            .then(function (r) {
                if (!r.ok) { throw new Error("css " + r.status); }
                return r.text();
            })
            .then(function (text) {
                var style = document.createElement("style");
                style.setAttribute(OPTIONS.markerAttr + "-css", "1");
                style.textContent = text;
                (document.head || document.documentElement).appendChild(style);
                state.cssOk = true;
                return true;
            })
            .catch(function () {
                // 退一步：普通 link
                return new Promise(function (resolve) {
                    var link = document.createElement("link");
                    link.rel = "stylesheet";
                    link.href = href;
                    link.onload = function () { state.cssOk = true; resolve(true); };
                    link.onerror = function () { resolve(false); };
                    (document.head || document.documentElement).appendChild(link);
                    setTimeout(function () { resolve(state.cssOk); }, 6000);
                });
            });
    }

    function loadScript(base) {
        return new Promise(function (resolve, reject) {
            var s = document.createElement("script");
            s.src = base + "katex.min.js";
            s.async = true;
            s.onload = function () { resolve(true); };
            s.onerror = function () { reject(new Error("script load failed")); };
            (document.head || document.documentElement).appendChild(s);
            setTimeout(function () { reject(new Error("script timeout")); }, 15000);
        });
    }

    function loadKatex() {
        if (W.katex && typeof W.katex.renderToString === "function") {
            state.katexReady = true;
            return Promise.resolve(true);
        }

        var i = 0;

        function next() {
            if (i >= OPTIONS.cdns.length) {
                state.lastError = "所有 CDN 都不可用";
                return Promise.resolve(false);
            }
            var base = baseUrlOf(OPTIONS.cdns[i++]);

            return loadScript(base)
                .then(function () {
                    if (!(W.katex && typeof W.katex.renderToString === "function")) {
                        throw new Error("katex global missing");
                    }
                    state.katexReady = true;
                    state.base = base;
                    return loadCss(base);
                })
                .then(function () {
                    log("KaTeX 已就绪：" + base);
                    return true;
                })
                .catch(function (e) {
                    state.lastError = String((e && e.message) || e).slice(0, 120);
                    log("CDN 失败，换下一个：" + base);
                    return next();
                });
        }

        return next();
    }

    /* ---------------------- 取出 LaTeX 源码 ---------------------- */

    // 站点可能原样保留 \[ \] / \( \) / $$ 这类定界符，渲染前要剥掉
    function unwrap(tex) {
        var t = String(tex || "").trim();
        var pairs = [
            ["\\[", "\\]"],
            ["\\(", "\\)"],
            ["$$", "$$"],
            ["$", "$"]
        ];
        for (var i = 0; i < pairs.length; i++) {
            var a = pairs[i][0], b = pairs[i][1];
            if (t.length > a.length + b.length && t.indexOf(a) === 0 && t.slice(-b.length) === b) {
                return t.slice(a.length, t.length - b.length).trim();
            }
        }
        return t;
    }

    /* ---------------------- 渲染 ---------------------- */

    function anchorOf(code) {
        var pre = null;
        try { pre = code.closest("pre"); } catch (e) { pre = null; }
        return pre || code;
    }

    // 只看「紧跟在源节点后面的那个兄弟」
    // —— 同一个父容器里常常有好几个公式块，
    //    按容器整体判断会把它人的公式算到自己头上。
    function markerAfter(code) {
        var anchor = anchorOf(code);
        if (!anchor) { return null; }
        var sib = anchor.nextElementSibling;
        if (sib && sib.hasAttribute && sib.hasAttribute(OPTIONS.markerAttr)) { return sib; }
        return null;
    }

    function alreadyHandled(code) {
        if (code.getAttribute(OPTIONS.markerAttr + "-done")) {
            // 标过 done 但兄弟没了（React 重渲染把它们拆散了）→ 需要重画
            return markerAfter(code) !== null;
        }
        // 站点自己渲染成功时，源码块会被替换成 .katex，不会再出现在这里；
        // 万一两种都在，就别重复画一遍
        var host = code.parentNode;
        if (!host) { return true; }
        try {
            if (host.querySelector(".katex") && !markerAfter(code)) {
                // 容器里已有站点自己画的公式，且不是我们的：跳过
                var own = host.querySelector("[" + OPTIONS.markerAttr + "]");
                if (!own) { return true; }
            }
        } catch (e) { /* ignore */ }
        return false;
    }

    function renderOne(code) {
        var tex = unwrap(code.textContent);
        if (!tex) { state.skipped++; return false; }

        var isBlock = false;
        try { isBlock = !!code.closest("pre"); } catch (e) { isBlock = false; }

        var html;
        try {
            html = W.katex.renderToString(tex, {
                displayMode: isBlock,
                throwOnError: false,
                strict: "ignore",
                trust: false
            });
        } catch (e) {
            state.failed++;
            state.lastError = String((e && e.message) || e).slice(0, 120);
            return false;
        }

        var holder = document.createElement(isBlock ? "div" : "span");
        holder.className = "m365-katex";
        holder.setAttribute(OPTIONS.markerAttr, "1");
        if (isBlock) { holder.style.textAlign = "center"; }
        holder.innerHTML = html;

        var anchor = isBlock ? (code.closest("pre") || code) : code;
        if (!anchor || !anchor.parentNode) { state.failed++; return false; }

        // React 重渲染时可能换掉源节点但留下我们上一轮插入的公式，
        // 不清掉就会出现两份。只清理紧跟在源节点后面的那一个。
        var host = anchor.parentNode;
        var old = markerAfter(code);
        if (old && old !== holder) { host.removeChild(old); }

        // 源码藏起来，公式插在它后面
        try { anchor.style.display = "none"; } catch (e) { /* ignore */ }
        host.insertBefore(holder, anchor.nextSibling);

        code.setAttribute(OPTIONS.markerAttr + "-done", "1");
        state.rendered++;
        return true;
    }

    function scan() {
        if (!state.enabled || !state.katexReady) { return; }
        state.scans++;

        var blocks;
        try { blocks = document.querySelectorAll(OPTIONS.mathSelector); } catch (e) { return; }
        if (!blocks.length) { return; }

        var pending = [];
        for (var i = 0; i < blocks.length; i++) {
            if (!alreadyHandled(blocks[i])) { pending.push(blocks[i]); }
        }
        if (!pending.length) { return; }

        var ok = 0;
        for (var j = 0; j < pending.length; j++) {
            if (renderOne(pending[j])) { ok++; }
        }
        if (ok) { log("本轮渲染 " + ok + " 个公式"); }
    }

    var scanTimer = null;
    function scheduleScan() {
        if (scanTimer) { return; }
        scanTimer = setTimeout(function () {
            scanTimer = null;
            try { scan(); } catch (e) { state.lastError = String(e).slice(0, 120); }
        }, OPTIONS.scanDelayMs);
    }

    function observe() {
        try {
            var mo = new MutationObserver(function (records) {
                for (var i = 0; i < records.length; i++) {
                    var r = records[i];
                    if (r.addedNodes && r.addedNodes.length) { scheduleScan(); return; }
                    if (r.type === "characterData") { scheduleScan(); return; }
                }
            });
            mo.observe(document.documentElement || document, {
                childList: true,
                subtree: true,
                characterData: true
            });
        } catch (e) {
            state.lastError = String(e).slice(0, 120);
        }
    }

    /* ---------------------- 启动 ---------------------- */

    function boot() {
        observe();

        loadKatex().then(function (ok) {
            if (ok) { scan(); return; }
            log("KaTeX 载入失败，脚本待命");
        });

        // 兜住「先载入、后出现公式」的情况
        setInterval(function () {
            if (!state.enabled || !state.katexReady) { return; }
            scan();
        }, 2500);

        try {
            W.__M365MathFallback = {
                version: "1.0.0",
                options: OPTIONS,
                state: state,
                scan: scan,
                disable: function () { state.enabled = false; return true; },
                enable: function () { state.enabled = true; scan(); return true; },
                // 移除本脚本插入的公式，恢复源码显示
                clear: function () {
                    var nodes = document.querySelectorAll("[" + OPTIONS.markerAttr + "]");
                    for (var i = 0; i < nodes.length; i++) {
                        if (nodes[i].parentNode) { nodes[i].parentNode.removeChild(nodes[i]); }
                    }
                    var marks = document.querySelectorAll("[" + OPTIONS.markerAttr + "-done]");
                    for (var j = 0; j < marks.length; j++) {
                        marks[j].removeAttribute(OPTIONS.markerAttr + "-done");
                        try { marks[j].style.display = ""; } catch (e) { /* ignore */ }
                    }
                    var pres = document.querySelectorAll("pre");
                    for (var k = 0; k < pres.length; k++) {
                        try { pres[k].style.display = ""; } catch (e) { /* ignore */ }
                    }
                    state.rendered = 0;
                    return true;
                }
            };
        } catch (e) { /* ignore */ }

        log("已启动");
    }

    if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", boot);
    } else {
        boot();
    }
})();
