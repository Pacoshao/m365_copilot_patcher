// ==UserScript==
// @name         M365 Copilot 区域限制解除
// @namespace    https://github.com/Pacoshao/m365_copilot_patcher
// @version      6.0.0
// @description  解除 Microsoft 365 Copilot 的区域限制，让聊天界面在受限地区可用（含左侧导航补全）
// @author       Pacoshao
// @match        https://m365.cloud.microsoft/*
// @match        https://copilot.cloud.microsoft/*
// @run-at       document-start
// @grant        none
// @license      MIT
// ==/UserScript==

/*
 * 原理
 * ==================================================================
 * 区域受限时，站点不会给你聊天界面，而是停在 /chat/blocked，页面上写着
 * 「Copilot Chat 在你所在的区域不可用」。这个判断完全发生在客户端：
 * 服务端照常返回 200 和完整页面，是前端读完资格数据后自己把门关上的。
 *
 * 资格数据放在路由器的 loaderData 里。载体换过几次：
 *
 *   window.__staticRouterHydrationData    React Router 的内联 hydration 载荷（旧）
 *   window.__TSR_ROUTER__                 TanStack Router 实例（2026-12 起）
 *
 * 2026-12 那次改动很隐蔽：服务端照样下发 300KB 的 HTML、里面还带着
 * 完整载荷，但页面把它丢掉不用了——改成客户端再发一次 /_serverFn/ 请求
 * 拿数据，然后新建 __TSR_ROUTER__ 并把 store 塞进 loaderData。
 * 所以钩 __staticRouterHydrationData 会一直是 payloadSeen: 0。
 *
 * 载荷里带着判断所需的全部数据（实测）：
 *   eligibility.isCopilotEnabledRegion   区域是否开放   false
 *   eligibility.isCopilotEligible        账号是否具备资格 false
 *   appsConfig.isChatEligible            聊天入口开关
 *   coreAppsContent                      左侧导航条目（受限时只有 Search / Plugins）
 *
 * 所以在 document-start 把上面这些全局改成访问器，等站点赋值的那一刻
 * 深挖整棵载荷，就地改写上述字段并补全导航条目。
 * 前端读到的已经是放行后的数据，blocked 页不会出现，导航也能一次渲染正确。
 *
 * 认准「谁带着 eligibility 谁就是载体」，换载体时改 CARRIERS 一处即可。
 * ==================================================================
 */

(function () {
    "use strict";

    var W = (typeof unsafeWindow !== "undefined") ? unsafeWindow : window;

    /* ^^^^^^^^^^^^^^^^^^^^^^^^^^ 可调参数 ^^^^^^^^^^^^^^^^^^^^^^^^^^ */
    var OPTIONS = {
        // 仅在载荷显示「区域受限」时才动手，正常账号不受干扰
        engageOnlyWhenRegionBlocked: true,

        // 需要一并点亮的应用开关
        unlockApps: [
            "isChatEligible",
            "isLibraryEligible",
            "isProjectsEligible",
            "isConversationsEnabled",
            "isAgentsEnabled",
            "isTasksEligible",
            "isNavProjectsSectionEnabled"
        ],

        // 载荷深挖最大深度
        graphMaxDepth: 14,

        // 需要补全的左侧导航项。
        // 站点渲染规则：label 只有 1 个字符时，它把 id 当 key 去查自己的
        // 本地化文案；label 更长则原样显示。
        // chat 不能沿用官方 id（d870f6cd-…），否则会被截成单个「新」字。
        navItems: [
            { key: "chat", id: "M365CopilotNewChat", label: "New chat", labelZh: "新建聊天",
              path: "/chat", icon: "bebop-chats.svg", iconFilled: "bebop-chats-filled.svg" },
            { key: "library", id: "Library", label: "L", labelZh: "L",
              path: "/library", icon: "library.svg", iconFilled: "bebop-library-filled.svg" },
            { key: "projects", id: "Projects", label: "P", labelZh: "P",
              path: "/projects", icon: "bebop-projects.svg", iconFilled: "bebop-projects-filled.svg" },
            { key: "agents", id: "Agents", label: "Agents", labelZh: "智能体",
              path: "/agents", icon: "bebop-tasks.svg", iconFilled: "bebop-agents-filled.svg" }
        ],

        // 官方图标根地址
        iconBase: "https://res.public.onecdn.static.microsoft/midgard/versionless/m365copilotresources/apps/",

        debug: false
    };
    /* vvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvvv */

    var TAG = "[M365区域解锁]";
    var state = {
        engaged: false,      // 是否判定为受限并开始修补
        eligPatched: 0,
        appsPatched: 0,
        navPatched: 0,
        payloadSeen: 0,
        locale: null,
        lastHook: null,
        lastError: null
    };

    var ELIG_PATCH = {
        isCopilotEnabledRegion: true,
        isCopilotEligible: true,
        isOptedOutByAdmin: false,
        isError: false
    };

    function log() {
        if (!OPTIONS.debug) { return; }
        try {
            var a = Array.prototype.slice.call(arguments);
            a.unshift(TAG);
            console.log.apply(console, a);
        } catch (e) { /* ignore */ }
    }

    /* ---------------------- 单项修补 ---------------------- */

    function looksBlocked(e) {
        return !!e && (e.isCopilotEnabledRegion === false || e.isCopilotEligible === false);
    }

    function patchEligibility(e) {
        if (!e || typeof e !== "object") { return false; }
        if (e.isCopilotEnabledRegion === true && e.isCopilotEligible === true) { return false; }
        var keys = Object.keys(ELIG_PATCH);
        for (var i = 0; i < keys.length; i++) {
            if (e[keys[i]] !== ELIG_PATCH[keys[i]]) { e[keys[i]] = ELIG_PATCH[keys[i]]; }
        }
        return true;
    }

    function patchAppsConfig(a) {
        if (!a || typeof a !== "object") { return false; }
        var changed = false;
        for (var i = 0; i < OPTIONS.unlockApps.length; i++) {
            var k = OPTIONS.unlockApps[i];
            if (k in a && a[k] !== true) { a[k] = true; changed = true; }
        }
        return changed;
    }

    function isZh() {
        var loc = String(state.locale || "");
        if (/^zh/i.test(loc)) { return true; }
        if (loc) { return false; }
        try { return /^zh/i.test(navigator.language || ""); } catch (e) { return false; }
    }

    function patchNav(list) {
        if (!Array.isArray(list)) { return false; }
        var have = {};
        var maxPos = -1;
        for (var i = 0; i < list.length; i++) {
            var it = list[i];
            if (!it) { continue; }
            if (it.id) { have[it.id] = true; }
            if (typeof it.position === "number" && it.position > maxPos) { maxPos = it.position; }
        }

        var zh = isZh();
        var added = [];
        for (var j = 0; j < OPTIONS.navItems.length; j++) {
            var def = OPTIONS.navItems[j];
            if (have[def.id]) { continue; }
            maxPos++;
            added.push({
                id: def.id,
                label: (zh && def.labelZh) ? def.labelZh : def.label,
                path: def.path,
                iconSrc: OPTIONS.iconBase + def.icon,
                selectedIconSrc: OPTIONS.iconBase + def.iconFilled,
                coloredSelectedIcon: false,
                position: maxPos
            });
        }
        if (!added.length) { return false; }

        // 补在最前面，顺序与官方一致：新建聊天 → 库 → 工作区 → 智能体
        for (var k = added.length - 1; k >= 0; k--) { list.unshift(added[k]); }
        state.navPatched += added.length;
        log("已补全导航：" + added.map(function (x) { return x.label; }).join("、"));
        return true;
    }

    /* ---------------------- 载荷深挖 ---------------------- */

    function patchGraph(root) {
        if (!root || typeof root !== "object") { return 0; }
        var seen = new WeakSet();
        var changed = 0;

        function walk(o, depth) {
            if (!o || typeof o !== "object" || depth > OPTIONS.graphMaxDepth || seen.has(o)) { return; }
            seen.add(o);

            try {
                if (typeof o.locale === "string" && o.locale.length <= 16 && !state.locale) {
                    state.locale = o.locale;
                }
                if (o.eligibility && typeof o.eligibility === "object") {
                    if (looksBlocked(o.eligibility)) { state.engaged = true; }
                    if (state.engaged && patchEligibility(o.eligibility)) {
                        state.eligPatched++; changed++;
                    }
                }
                if (state.engaged) {
                    if (o.appsConfig && typeof o.appsConfig === "object") {
                        if (patchAppsConfig(o.appsConfig)) { state.appsPatched++; changed++; }
                    }
                    if (Array.isArray(o.coreAppsContent)) {
                        if (patchNav(o.coreAppsContent)) { changed++; }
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

        walk(root, 0);
        return changed;
    }

    /* ---------------------- 钩子 ---------------------- */

    // 载荷载体换过几次，每个都要挂：
    //   __staticRouterHydrationData  React Router 的内联 hydration 载荷（旧）
    //   __TSR_ROUTER__               TanStack Router 实例（现在这个）
    // 认准「谁带着 eligibility 谁就是载体」，换载体时往这里加一项即可。
    var CARRIERS = ["__TSR_ROUTER__", "__staticRouterHydrationData"];

    // 站点是先建好路由对象再赋值，赋完值可能还要补写
    // （loaderData 是后填的），所以除了赋值那一刻，
    // 之后几个时间点再补几次。
    var RECHECK_MS = [0, 50, 200, 600, 1500, 3000];

    function applyPayload(v, tag) {
        state.payloadSeen++;
        try {
            var n = patchGraph(v);
            if (n) {
                state.lastHook = tag;
                console.info(TAG, "已解除区域限制（" + tag + "，修补 " + n + " 处）");
            }
            return n;
        } catch (e) {
            state.lastError = String(e);
            return 0;
        }
    }

    function installHook() {
        var installed = [];

        for (var i = 0; i < CARRIERS.length; i++) {
            (function (name) {
                var real;
                try {
                    Object.defineProperty(W, name, {
                        configurable: true,
                        enumerable: true,
                        get: function () { return real; },
                        set: function (v) {
                            real = v;
                            applyPayload(v, name);
                            // loaderData 可能在赋值之后才补上，多补几次
                            for (var j = 0; j < RECHECK_MS.length; j++) {
                                setTimeout(function () {
                                    try { applyPayload(real, name); } catch (e) { /* ignore */ }
                                }, RECHECK_MS[j]);
                            }
                        }
                    });
                    installed.push(name);
                } catch (e) {
                    state.lastError = "无法挂载 " + name + "：" + String(e);
                }
            })(CARRIERS[i]);
        }

        state.lastHook = installed.length ? ("hooked:" + installed.join("+")) : "hook-failed";
    }

    installHook();

    /* ---------------------- 持续复检 ---------------------- */

    // 只在赋值那一刻修补是不够的：站点会在之后用新的 store 整体替换
    // loaderData（刷新后尤其明显——补丁明明打上了，界面还是只有搜索/插件）。
    // 所以再挂一个复检：定时回头看一次，直到导航真的渲染出来为止。
    var sweepTimer = null;
    var sweepStart = 0;
    var watchdogTimer = null;

    function sweep() {
        var carriers = [];
        for (var i = 0; i < CARRIERS.length; i++) {
            try {
                var v = W[CARRIERS[i]];
                if (v && typeof v === "object") { carriers.push(v); }
            } catch (e) { /* ignore */ }
        }
        for (var j = 0; j < carriers.length; j++) {
            try { patchGraph(carriers[j]); } catch (e) { state.lastError = String(e); }
        }
        return navRendered();
    }

    // 导航是否已经把该有的项都画出来了
    function navRendered() {
        try {
            var anchors = document.querySelectorAll('a[href^="/"]');
            var paths = {};
            for (var i = 0; i < anchors.length; i++) {
                var h = anchors[i].getAttribute("href") || "";
                paths[h.split("?")[0]] = true;
            }
            var need = 0, have = 0;
            for (var k = 0; k < OPTIONS.navItems.length; k++) {
                need++;
                if (paths[OPTIONS.navItems[k].path]) { have++; }
            }
            return need > 0 && have >= need;
        } catch (e) { return false; }
    }

    // 高频窗口：载荷刚到位时连续补几次
    function startSweep() {
        if (sweepTimer) { return; }
        sweepStart = Date.now();
        sweepTimer = setInterval(function () {
            sweep();
            var elapsed = Date.now() - sweepStart;
            if (elapsed > 15000) {
                clearInterval(sweepTimer);
                sweepTimer = null;
            }
        }, 400);
    }

    // 常驻看门狗：站点可能在任何时候拿新 store 覆盖一次再重画，
    // 单靠「一次性窗口 + MutationObserver」会漏——窗口结束时若正好
    // 处于补好的状态，之后被覆盖就没有任何事件再来触发补丁。
    // 这里低频盯着，只有导航真的缺项时才动手。
    function startWatchdog() {
        if (watchdogTimer) { return; }
        watchdogTimer = setInterval(function () {
            if (!state.engaged) { return; }
            if (navRendered()) { return; }
            sweep();
        }, 1500);
    }

    // 站点重新挂载导航时（站内跳转、新开聊天）再扫一轮
    try {
        var mo = new MutationObserver(function () {
            if (!navRendered()) { startSweep(); }
        });
        if (document.documentElement) {
            mo.observe(document.documentElement, { childList: true, subtree: true });
        } else {
            document.addEventListener("DOMContentLoaded", function () {
                mo.observe(document.documentElement, { childList: true, subtree: true });
            });
        }
    } catch (e) { /* ignore */ }

    // 载荷赋值后就开始盯着
    var origApply = applyPayload;
    applyPayload = function (v, tag) {
        var n = origApply(v, tag);
        if (state.engaged) { startSweep(); startWatchdog(); }
        return n;
    };

    try {
        W.__M365RegionUnlock = {
            version: "6.0.0",
            options: OPTIONS,
            status: state,
            patchPayload: function (o) { return patchGraph(o); }
        };
    } catch (e) { /* ignore */ }
})();
