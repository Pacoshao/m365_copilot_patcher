# M365 Copilot 增强脚本

三个独立的油猴脚本：

| 文件 | 作用 |
| --- | --- |
| `m365-copilot-region-unlock.user.js` | 解除 Copilot Chat 的区域限制，并补全左侧导航 |
| `m365-copilot-model-lock.user.js` | 锁定模型，刷新、新建聊天都不会回到「自动」 |
| `m365-copilot-math-fallback.user.js` | 站点公式渲染坏掉时的临时兜底 |

> 都需要能正常访问 Microsoft 服务（受限地区请自备代理）。
> 脚本只处理前端门槛，不代理任何流量。

---

## 1. 区域限制解除

区域受限时，站点停在 `/chat/blocked`，页面上写着「Copilot Chat 在你所在的区域不可用」。
这个判断完全发生在客户端：服务端照常返回 200 和整份页面，是前端读完资格数据后自己关的门。

资格数据放在路由器的 `loaderData` 里。脚本在 `document-start` 把承载它的全局
改成访问器，等站点赋值的那一刻深挖整棵载荷，就地改写下列字段。

| 字段 | 受限时 | 改为 |
| --- | --- | --- |
| `eligibility.isCopilotEnabledRegion` | `false` | `true` |
| `eligibility.isCopilotEligible` | `false` | `true` |
| `appsConfig.isChatEligible` 等 | `false` | `true` |
| `coreAppsContent` | 只有 `Search` / `Plugins` | 补上缺失的导航项 |

前端读到的已经是放行后的数据，blocked 页不会出现，导航也能首屏一次渲染正确。

### 载体换过几次

这个载荷的挂载点历史上变过三次：

| 时间 | 载体 |
| --- | --- |
| 较早 | TanStack 的 `self.$_TSR` + `$_TSR.router` |
| 2026-11 | React Router 的 `window.__staticRouterHydrationData` |
| 2026-12 | TanStack Router 的 `window.__TSR_ROUTER__` |

排查时认准「谁带着 `eligibility` 谁就是载体」。脚本同时挂多个载体
（`CARRIERS` 数组），换载体时往里加一项即可，不用改别的。
`__M365RegionUnlock.status.lastHook` 会告诉你这次是哪一项生效的
（现在应为 `__TSR_ROUTER__`）。

### 2026-12 那次为什么难查

这次改动很隐蔽，值得记一笔：

- 服务端**照样**返回 300KB 的 HTML，里面还带着完整载荷（含 `eligibility`）；
- 但页面把它**丢掉不用了**，改成客户端再发一次 `/_serverFn/` 请求拿数据；
- 然后新建 `__TSR_ROUTER__`，把 store 塞进 `loaderData`。

所以钩 `__staticRouterHydrationData` 会一直是 `payloadSeen: 0` —— 钩子装得好好的，
只是那个全局从头到尾没人赋值。而且：

- `document.documentElement.outerHTML` 里搜不到 `isCopilotEnabledRegion`
  （29KB DOM vs 318KB 响应体），容易误判成「载荷没了」；
- 直接 `fetch(location.href)` 反而能搜到（那是重新请求服务端，不是页面实际用的数据）。

### 光钩赋值那一刻不够

站点会在之后用新的 store **整体替换** `loaderData`。实测：赋值那刻补丁打上了、
`coreAppsContent` 变成 6 项，但界面仍然只画 2 项——因为渲染读的是替换后的新对象。

所以脚本分两层补：

| 机制 | 频率 | 作用 |
| --- | --- | --- |
| `startSweep` | 400ms，持续 15 秒 | 载荷刚到时的密集补丁 |
| `startWatchdog` | 1500ms，常驻 | 只在导航真的缺项时才动手 |
| `MutationObserver` | 事件驱动 | 导航被重挂时立刻再补一轮 |

**常驻看门狗是必需的，不是保险。** 试过只靠「一次性窗口 + MutationObserver」：
窗口结束时如果正好处于补好的状态，之后站点再覆盖就没有任何事件来触发补丁，
导航会无声地退回两项。这个问题靠单次窗口解决不了，只能常驻低频盯着。

把这一层关掉后实测：首屏和刷新都会间歇性只剩「搜索 / 插件」。

### 左侧导航

补齐的入口：新建聊天 `/chat`、库 `/library`、工作区 `/projects`、智能体 `/agents`。
图标全部使用线上实际存在的官方资源。

两条站点渲染规则：

- **label 只有 1 个字符时**，站点把它当 key，用 id 去查自己的本地化文案；
  label 更长则原样显示。所以 Projects/Library 传单字符，由站点显示「工作区」「库」。
- **不能沿用官方 chat 的 id**（`d870f6cd-…`）：站点会认出它并套用自己的文案，
  中文下会被截成单个「新」字。换普通 id + 显式 label 即可。

### 实测

- 在真实受限账号上停在 `/home`，导航五项齐全，能正常收发消息。
- 站内跳转（库、工作区）之后再整页刷新，导航依然完整（刷新后 1.5 秒内齐）。
- 区域限制纯粹是前端门槛，服务端不拦截。
- 与模型锁定脚本同时启用互不干扰。

---

## 2. 锁定模型

站点不记忆模型选择：刷新、新建聊天、换会话都会回到「自动」。

这个脚本 **不模拟任何点击**。它改的是数据层：

- 「当前用哪个模型」放在服务端返回的 store 快照里
  （现在是 `GET /resources/app-shell-action`，正文是普通 JSON）。
- 页面拿到这份数据之后才会渲染模型选择器。

所以脚本在 `document-start` 包住 `fetch`，在正文交给页面解析之前，
把里面代表当前模型的 `defaultModelSelectionId` 换成你要的那个 id。
界面第一次渲染出来就是你选的模型，没有闪烁，也不会「先显示自动再被点回来」。

### 同一份载荷里有 6 份拷贝

这是踩坑换来的：模型元数据在一份响应里平均出现 6 次，
但 UI 到底读哪一份并不固定。只改第一份会出现「数据改了、按钮没变」，
所以脚本会把所有副本一起改写（`state.patched` 会显示实际改了几处）。

### 最重要的一条：只改官方列表里确实存在的 id

2026-11 官方把模型收成 3 项（`Magic` / `Chat` / `Reasoning`），下线了 `Gpt_5_6_*` 那批。
如果本地还记着已下架的 id，脚本把它写进载荷后，前端找不到对应选项，
结果是 **整个模型选择器直接被隐藏**——不报错、不降级，就是悄悄地不渲染。

所以每次改写前都用同一份载荷里的 `availableModelSelectionOptions` 校验：
目标 id 不在列表里就放弃改写、清掉本地记录，并在 `state.staleCleared` 记一次。
宁可这次不锁定，也要保住控件。

### 模型 id 从哪来

脚本里没有任何写死的模型名：

| 数据 | 来源 |
| --- | --- |
| 可选模型清单 | `availableModelSelectionOptions`（逐项展平 `itemGroup`）|
| 菜单项 → id | 菜单项文本前缀匹配 `menuItemTitle`；对不上时按菜单顺序对位 |
| 锁定目标的合法性 | 同一份载荷里的可选项 id 集合 |

官方新增、下线或改名模型都不需要改脚本。

### 什么时候跟随你、什么时候不跟随

| 场景 | 有没有菜单点击 | 脚本行为 |
| --- | --- | --- |
| 你在菜单里点了另一个模型 | 有 | 跟随，把锁定目标换成新的 |
| 你点了「新建聊天」 | 没有 | 不跟随，直接把你选的模型写回去 |
| 整页刷新 | 没有 | 同上 |

判据就是「有没有真的点过 `[role="menuitemradio"]`」。站点重置选择器不会产生这个事件，
所以锁定目标不会被站点自己的重置冲掉——这也正是「一新建聊天就变回自动」的根因。

点完之后暂停改写几秒（`pickWindowMs`），让站点的改动先生效，不跟你抢。
学完新目标后会同步改掉内存里已解析的副本，否则站内跳转会重新挂载并读到旧值。

---

## 3. 公式渲染兜底

**这是临时脚本，官方修好后直接卸载即可。**

2026-12 站点发布后，它自己的 KaTeX 懒加载坏了。代码里写着要加载：

```js
Promise.all([n.e(170628), n.e(933828), n.e(733270), n.e(879400), n.e(272049)])
```

但发布出去的 chunk 映射表（`globalThis.__m365ChunkFiles_aab981e2`）里只有 18 项，
上面这些 id 全都不在，于是请求 URL 被拼成 `170628.undefined.chunk.js`，全部 404：

```
Loading chunk 170628 failed after 5 retries.
```

结果是回复里的公式停在 LaTeX 源码状态：

```html
<pre><code class="language-math">A = \pi r^2</code></pre>
```

这是**官方的构建问题**，与区域解锁和模型锁定都无关——卸掉那两个脚本、用干净页面打开，
公式一样不渲染。

### 这个脚本做什么

从 CDN 载入 KaTeX（jsDelivr → unpkg → cdnjs 依次回退），
把页面里的 `code.language-math` 渲染成公式，源码块隐藏。

- 用 `MutationObserver` 盯着 DOM，流式输出过程中新出现的公式也会被渲染。
- 块级公式（在 `<pre>` 里）按 `displayMode` 排版，行内公式按行内排版。
- 官方修好后，页面里不会再出现 `code.language-math` 源码块，脚本自动什么都不做。

### 两个实现细节

**去重按「紧邻的下一个兄弟节点」判断，不按容器。** 同一个容器里常常有好几个公式块，
按容器整体判断会把别人的公式算成自己的，导致漏渲染或重复渲染。

**标记了已渲染但公式不见了时会重画。** React 重渲染可能拆散节点对，
只认标记不管实际节点会对空白区域摆烂。

---

## 安装

1. 安装 Tampermonkey（篡改猴）或 Violentmonkey（暴力猴）。
2. 新建脚本，把对应 `.user.js` 的内容整个粘贴进去保存。
3. 打开 <https://m365.cloud.microsoft/> 或 <https://copilot.cloud.microsoft/> 并登录，刷新一次。

三个脚本可同时安装，`@match` 相同但职责不同。

## 注意事项

- 区域脚本只在载荷显示受限时才介入，正常账号不受干扰
  （改 `OPTIONS.engageOnlyWhenRegionBlocked` 可强制）。
- 模型脚本默认沿用上次的锁定目标；想手动指定用下面调试入口里的 `lock()`。
- 都有 `OPTIONS.debug` 开关，控制台会打印判定和动作。

## 调试入口

```js
// 区域
__M365RegionUnlock.status    // { engaged, eligPatched, appsPatched, navPatched, payloadSeen, lastHook }
__M365RegionUnlock.patchPayload(obj)   // 手动对某个对象跑一次修补

// 锁定模型
__M365ModelLock.current()        // 当前锁定目标
__M365ModelLock.lock('Reasoning')// 手动指定，刷新后生效
__M365ModelLock.state            // { responses, patched, optionIds, locked, staleCleared, lastError }
__M365ModelLock.unlock()         // 清除锁定

// 公式兜底
__M365MathFallback.state          // { katexReady, base, cssOk, rendered, failed, scans, lastError }
__M365MathFallback.scan()         // 立刻扫一次
__M365MathFallback.disable()      // 关掉（官方修好后用这个先试）
__M365MathFallback.clear()        // 移除本脚本插入的公式，恢复源码显示
```

失效时按顺序排查：

1. `__M365RegionUnlock.status.lastHook` 应为 `__TSR_ROUTER__`、`payloadSeen` 大于 0；
   若 `payloadSeen` 一直是 0，说明钩的全局站点不再赋值了——按「谁带着 eligibility
   谁就是载体」去找新的，加进 `CARRIERS`。若是 `hook-failed`，说明连挂都挂不上。
2. 资格字段是否还叫 `eligibility.isCopilotEnabledRegion` / `isCopilotEligible`。
3. 锁定脚本失效时看 `__M365ModelLock.state.responses` / `patched`：
   `responses` 为 0 说明接口路径不再是 `app-shell-action`，
   `patched` 为 0 说明载荷里不再有 `defaultModelSelectionId`。
4. 模型选择器整个消失时看 `state.staleCleared`：
   大于 0 说明本地记的模型已被官方下架、脚本主动放弃了锁定，
   这时 `localStorage` 里的记录会被清掉，刷新即恢复控件。
5. 公式兜底失效时看 `__M365MathFallback.state`：
   `katexReady` 为 false 说明三个 CDN 都不通；`rendered` 不再增长说明
   站点的源码块结构变了（不再是 `code.language-math`）。
