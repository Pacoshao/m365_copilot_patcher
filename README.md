# M365 Copilot 增强脚本

两个独立的油猴脚本：

| 文件 | 作用 |
| --- | --- |
| `m365-copilot-region-unlock.user.js` | 解除 Copilot Chat 的区域限制，并补全左侧导航 |
| `m365-copilot-model-lock.user.js` | 锁定模型，刷新、新建聊天都不会回到「自动」 |

---

## 1. 区域限制解除

区域受限时，站点会在 hydration 阶段由 TanStack 路由守卫抛 307，整页跳去搜索页 `/search`。
守卫读取的是 SSR 内联下发的 streamed 路由载荷：

```html
<script>self.$_TSR = {...}</script>
<script>$_TSR.router = ($R => ($R[0] = {manifest, matches, dehydratedData}))(...)</script>
```

载荷里带着判断所需的全部数据，因此脚本只在 `document-start` 做一件事：
把 `window.$_TSR` 改成访问器，等站点给 `router` 赋值的那一刻深挖整棵载荷，就地改写。

| 字段 | 受限时 | 改为 |
| --- | --- | --- |
| `eligibility.isCopilotEnabledRegion` | `false` | `true` |
| `eligibility.isCopilotEligible` | `false` | `true` |
| `appsConfig.isChatEligible` 等 | `false` | `true` |
| `coreAppsContent` | 只有 `Search` / `Plugins` | 补上缺失的导航项 |

守卫拿到的已经是放行后的数据，跳转不会发生；导航也在首屏一次渲染正确。

### 左侧导航

补齐的入口：新建聊天 `/chat`、库 `/library`、工作区 `/projects`、智能体 `/agents`。
图标全部使用线上实际存在的官方资源。

两条站点渲染规则：

- **label 只有 1 个字符时**，站点把它当 key，用 id 去查自己的本地化文案；
  label 更长则原样显示。所以 Projects/Library 传单字符，由站点显示「工作区」「库」。
- **不能沿用官方 chat 的 id**（`d870f6cd-…`）：站点会认出它并套用自己的文案，
  中文下会被截成单个「新」字。换普通 id + 显式 label 即可。

### 实测

- 在真实受限账号上稳定停在 `/home`，输入框可用，能正常收发消息。
- 区域限制纯粹是前端门槛，服务端不拦截。

---

## 2. 锁定模型

站点不记忆模型选择：刷新、新建聊天、换会话都会回到「自动」。

这个脚本 **不模拟任何点击**。它改的是数据层：

- 「当前用哪个模型」放在服务端返回的 store 快照里
  （`POST /_serverFn/<hash>`，正文不是 JSON，而是压缩过的键值表）。
- 页面拿到这份数据之后才会渲染模型选择器。

所以脚本在 `document-start` 包住 `fetch`，在正文交给页面解析之前，
把里面代表当前模型的 `defaultModelSelectionId` 换成你要的那个 id。
界面第一次渲染出来就是你选的模型，没有闪烁，也不会有「先显示自动再被点回来」。

### 载荷怎么改

服务端把对象压成键值表，键名在 `k` 数组、值按顺序排在 `v` 数组：

```json
{"t":10,"p":{"k":["defaultModelSelectionId","availableModelSelectionOptions",...],
             "v":[{"t":1,"s":"Magic"}, ...]}}
```

所以要按顺序定位 `defaultModelSelectionId` 对应的那一格再替换，不能简单字符串替换
（`availableModelSelectionOptions` 里同样会出现 `Magic` / `Chat` 之类的字面量）。

### 模型 id 从哪来

脚本里没有任何写死的模型名。它记录的是「你当前实际选中的那个 id」：

| 数据 | 来源 |
| --- | --- |
| 可选模型清单 | `modelSelectorMetadata.availableModelSelectionOptions`（服务端下发，逐项展平 `itemGroup`）|
| 显示名 → id | 同上的 `shortTitle` / `menuItemTitle` 与 `id` |
| 你在界面上选的 | 模型选择器按钮的 `aria-label`（去掉「，模型选择器」后缀）|

官方新增、下线或改名模型都不需要改脚本。

### 什么时候跟随你、什么时候不跟随

这是两件事，必须分开：

| 场景 | 有没有菜单点击 | 脚本行为 |
| --- | --- | --- |
| 你在菜单里点了另一个模型 | 有 | 跟随，把锁定目标换成新的 |
| 你点了「新建聊天」 | 没有 | 不跟随，直接把你选的模型写回去 |
| 整页刷新 | 没有 | 同上 |

判据就是「有没有真的点过 `[role="menuitemradio"]`」。站点重置选择器不会产生这个事件，
所以锁定目标不会被站点自己的重置冲掉——这也正是「一新建聊天就变回自动」的根因。

跟随的时候还有两个细节：

- 点完之后暂停改写几秒（`pickWindowMs`），让站点的改动先生效，不跟你抢。
- 按钮文字要连续几次采样一致才认（`stableSamples`），避免把过渡态记下来。

学完新目标后会同时改掉 store 里的默认值：载荷改写只影响「下一次」取到的数据，
已经解析进 store 的旧默认值会在新建聊天时被重新读出来，把模型顶回旧的。

---

## 安装

1. 安装 Tampermonkey（篡改猴）或 Violentmonkey（暴力猴）。
2. 新建脚本，把对应 `.user.js` 的内容整个粘贴进去保存。
3. 打开 <https://m365.cloud.microsoft/> 或 <https://copilot.cloud.microsoft/> 并登录，刷新一次。

两个脚本可同时安装，`@match` 相同但职责不同。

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
__M365ModelLock.current()        // 当前锁定目标（没设过就返回从载荷里学到的）
__M365ModelLock.lock('Reasoning')// 手动指定，刷新后生效
__M365ModelLock.state            // { responses, tables, rewritten, locked, learned, error }
__M365ModelLock.unlock()         // 清除锁定
```

失效时按顺序排查：

1. `__M365RegionUnlock.status.lastHook` 应为 `tsr`、`payloadSeen` 大于 0；
   若为 `tsr-failed`，说明 `$_TSR` 这个入口变了。
2. 资格字段是否还叫 `eligibility.isCopilotEnabledRegion` / `isCopilotEligible`。
3. 锁定脚本失效时看 `__M365ModelLock.state.responses` / `tables` / `rewritten`：
   `responses` 为 0 说明接口路径不再是 `/_serverFn/`，
   `tables` 为 0 说明载荷里不再有 `defaultModelSelectionId` 这个键。
