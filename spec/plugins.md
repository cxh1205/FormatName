# 插件接口（预留，不实现）

本文件描述**预留**的插件接口形状。插件当前**没有实现**，也没有任何入口；
写在这里是为了固定未来的接口，避免将来各写各的。

## 现状

| 位置 | 内容 | 状态 |
| :--- | :--- | :--- |
| `packages/core-ts/src/types.ts` | `PluginCapability` / `PluginManifest` / `PluginInstance` / `PluginRunOptions` / `ExtractResult` 等类型（均标注 `@deprecated`） | 仅有类型 |
| `src-tauri/src/commands/plugin_bridge.rs` | `run_plugin` / `SearchCandidate` 等骨架 | 仅有骨架 |
| `src/engine/contract.ts` | `EngineCapabilities.plugins` | 恒为 `false` |

硬约束（AGENTS.md §1.5、§8）：

1. 插件**不注册命令、不接入任何流程**；`plugin_bridge.rs` 里的函数不会出现在
   `invoke_handler` 里。
2. **Web 端不实现插件**：`capabilities.plugins` 两端恒为 `false`，界面不出现插件入口。
3. **核心只做文件名匹配**：不读文件内容，不按扩展名写业务分支。
4. **关键词推荐不得通过插件修改**：阈值与开关统一走 `KeywordPolicy`
   （`shortNumericDigits` / `longTextLimit` / `maxColumns` / `includeDuplicateColumns` / `numbering`）。

## 预留方向

未来的插件用于「**不同的文件名 / 文档内容检索逻辑**」——即在第 5 步给出**额外的匹配来源**，
而不是改变匹配规则本身。

接口形状：

```ts
run(files, roster, keywords, options) -> SearchCandidate[]
```

- `files`：待匹配的文件名列表（`string[]`）。
- `roster`：当前花名册（`RosterData | null`）。
- `keywords`：当前选中的关键词（`readonly string[]`）。
- `options`：插件自己的开关（结构由插件清单声明）。
- 返回 `SearchCandidate[]`：每个候选至少带 `fileName`、`score`，可选 `matchedRow`
  （对应花名册行号）。

调用约定：

- 带 `signal`（可取消）与进度回调。
- 返回值只影响**候选来源**，不改变核心匹配规则，也不改变映射与执行。
- 插件**不联网**、不写盘、不改工作流状态；一切状态变更仍走 `engine` 的标准方法。

## 落地时要补的东西

1. `spec/plugins.md` 补充插件清单格式（manifest）与版本约束。
2. 桌面端：把 `plugin_bridge.rs` 升级成真实的子进程调用（含超时、退出码、参数白名单）。
3. 前端：`EngineCapabilities.plugins` 改成按安装情况取值；界面在第 5 步给出「候选来源」选择。
4. 两端夹具：为插件候选的**排序与去重**规则补 `spec/conformance/` 断言。
5. 安全：插件二进制的路径来源、签名与权限模型要先定下来，再谈「装得上」。

在上述条目全部完成之前，**不要**在界面里出现插件入口。
