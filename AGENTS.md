# AGENTS.md — FormatName 实现手册

本文件面向 AI 编码助手与维护者。**写任何代码之前先读完本文。**
项目的核心约束不是「功能多」，而是：**一套契约、两套引擎、核心薄、外壳只做适配、六步状态机不可绕过**。
本文是入库的长期规则；一次性的迁移计划在本地 `upgrade/UPGRADE-MANUAL.md`（不入库，存在时优先按它执行）。

## 1. 绝对约束（违反即拒绝合并）

1. **前端只通过 `engine` 访问领域能力。** `src/components/**` 与 `src/composables/**` 只能 import `src/engine/**`、`src/i18n/**`、`src/lib/ui/**`。禁止直接 import `@tauri-apps/*`、`@formatname/core-ts`、任何 Rust 命令名。
2. **`src/engine/desktop/**` 是唯一允许 import `@tauri-apps/*` 的目录。** 平台判断（`isTauri()`）只允许出现在 `src/engine/**`。
3. **Rust 外壳必须薄。** `src-tauri` 只做参数转换 + 调用 `crates/core`、`crates/platform`。`crates/core` 零文件 IO、零平台 API、零 `cfg(target_os)`、零 UI 文案。`crates/platform` 承担全部 IO 与平台差异。
4. **六步状态机不可绕过**：`step: 1 | 2 | 3 | 4 | 5 | 6`；第 5 步未完成映射不能进第 6 步；回到前面步骤替换数据时后续步骤必须按 §5.3 重置。
5. **只做文件名匹配。** 核心代码不读文件内容，不按扩展名写业务分支。插件只保留类型与 Rust 骨架：**不注册命令、不接入任何流程**；Web 端不实现插件。
6. **禁止网络请求。** 唯一例外是用户显式动作（打开 Release 链接、下载 fmn）。
7. **默认安全。** CLI 写盘必须显式 `--yes`；重命名走两阶段（临时名 → 目标名）；每次执行写 manifest；拒绝路径穿越；不删除用户文件（迁移只复制）。
8. **核心不产出文案。** `core` 只返回码（`reasonCode` / `problem` / `failure` / `block`），文案由外壳按 `spec/messages/{zh-CN,zh-TW,en}.json` 映射。
9. **规则变更必须 spec-first。** 先改 `spec/*.md` 与 `spec/conformance/*.json`，再改两端实现，再补两端测试；`pnpm parity` 必须覆盖到新 case。
10. **技术栈边界。** Vue 3 + Vite + Vitest + Tauri 2 + Rust。不引入 Pinia / Vuex / Tailwind / GSAP / 组件库 / 数据库（状态就是 JSON）。
11. **不要在桌面端保留第二份 TS 规则实现**；也不要让 Web 引擎「顺手」实现桌面专属能力（列目录、执行重命名、撤销、fmn 引导一律 `UNSUPPORTED`）。

## 2. 目录结构（目标态）

```
formatname/
├── src/                    # 前端（Vite + Vue 3，桌面与网页共用同一份）
│   ├── components/         # 展示与交互
│   ├── composables/        # 状态与交互编排（只依赖 engine）
│   ├── engine/             # 契约 + 平台实现（唯一分叉点）
│   │   ├── contract.ts     # Engine 接口、DTO、能力位、错误码
│   │   ├── web/            # 调 @formatname/core-ts
│   │   ├── desktop/        # invoke 封装
│   │   └── shared/         # 浏览器相关：HTML 表格展平、剪贴板、读文件、UA 推断
│   ├── i18n/               # 界面文案（中文原文为 key）+ 码表映射
│   ├── lib/ui/             # 纯 UI 工具（颜色、格式化等）
│   ├── styles/             # tokens.css（--accent 默认紫色）+ global.css
│   └── test/setup.ts       # 固定 UA 等测试环境
├── packages/core-ts/       # Web 引擎的纯逻辑（零 DOM、零平台 API、零文案）
├── crates/
│   ├── core/               # formatname-core：纯逻辑（与 core-ts 同构）
│   ├── platform/           # formatname-platform：IO 与平台
│   └── cli/                # fmn（clap）
├── src-tauri/              # Tauri 外壳（formatname-desktop，二进制名 FormatName）
├── spec/                   # 契约文档 + 一致性夹具 + 共享码表 + 产物命名
├── skills/fmn/             # SKILL.md + references/（CLI 构建时内联）
├── docs/                   # ARCHITECTURE.md、ROADMAP.md、CHANGELOG.md
├── scripts/                # check-* / release-* 脚本（.mjs）+ scripts/__tests__/
├── artifacts/              # 统一产物目录（gitignore）
└── .github/workflows/      # ci.yml、release.yml
```

依赖方向（只允许顺着箭头）：

```
components → composables → engine → (web → @formatname/core-ts) | (desktop → Tauri IPC → src-tauri → crates/core + crates/platform)
crates/cli → crates/core + crates/platform
spec/ ← 被两端测试与 scripts 读取（不产生运行时依赖）
```

## 3. 双引擎契约

- 契约定义在 `src/engine/contract.ts`，是**唯一**的前端 ↔ 领域能力边界。所有方法返回 `Promise`（Web 引擎内部同步也必须 `async`）。
- `engine.capabilities` 暴露能力位：`listFolder` / `executeRename` / `undoRename` / `pickFolder` / `cliGuide` / `sharedState` / `plugins`。UI 依据能力位渲染入口，**不要自己判断平台**。
- 错误一律 `EngineError` + `code`：`UNSUPPORTED | INVALID_INPUT | PARSE_FAILED | NOT_FOUND | CONFLICT | LOCKED | IO | INTERNAL`。
- DTO 字段名统一 camelCase（Rust 侧 `#[serde(rename_all = "camelCase")]`）；时间用 ISO 8601 字符串；不要出现 `NaN` / `undefined`（用 `null`）。
- 花名册文件走 `bytes`（桌面端 IPC 用 base64，上限 32 MB，超限 `INVALID_INPUT`）。
- **规则也是引擎能力**：`evaluate(state)` 一次返回 `{ blockReason, canAdvance, furthestReachable, clampedStep }`；`resetAfter*` / `sanitizeState` 同理。UI 必须用「pending 守卫」：规则计算在途时禁用「下一步」与步骤直达按钮，并丢弃过期结果（序列号比对）。
- 改契约的流程：`contract.ts` → `spec/engine-contract.md` → 两端实现 → `src-tauri` 命令 → 两端测试 → `docs/CHANGELOG.md`。

## 4. 核心规则摘要（细节以 `spec/*.md` 为准）

| 领域 | 必须保持的不变量 |
| :--- | :--- |
| 花名册规范化 | 单元格 → 字符串规则统一（文本保前导零、整数无千分位、日期 ISO、公式取缓存值）；清洗删除零宽字符、NBSP→空格、CRLF→LF、trim；`normalizeTable` 删全空行 / 补齐行宽 / 删尾部全空列；重名表头追加 ` (2)`；`.txt` 不作为花名册来源 |
| 列统计 | `nonEmpty` / `unique` / `duplicateGroups` / `nonEmptyRate` / `allNumeric` / `maxDigits` / `maxLength`（按码点） |
| 关键词推荐 | 号码类 → 姓名类 → 其余唯一列（不再限 3 列）；跳过序号类、≤ `shortNumericDigits` 位纯数字、日期时间、`> longTextLimit` 码点的长文本；兜底取 `usable[0]`；阈值与开关统一走 `KeywordPolicy`（**不再有策略注册表 / 插件**） |
| 匹配 | 归一化（Unicode 小写 + 删空白集 + 删分隔符集）；纯数字关键词要求两侧非数字；命中数优先、其次关键词优先级；并列 → `duplicate`；多文件命中同一行 → 全部降级 `duplicate` |
| 命名 | 字段段 `trim`、分隔符段原样；`sanitizeFileName` 删非法字符、折叠空白、去首尾点与空白、截断到 **120 码点**；保留原扩展名（含大小写） |
| 计划 | 未映射 / 生成不出名字进 `problems`；重名与撞名按 `onConflict` 处理（默认 `suffix`，从 `(1)` 开始）；占用判定统一小写；三平台都按大小写不敏感判重；`pairs` 与 `problems` 按 `entries` 顺序 |
| shell 命令 | 五种 shell 的引用规则逐字节一致（PowerShell 单引号翻倍、CMD 剔除双引号、POSIX 转义 `"\$\``）；空计划返回空串；行间 `\n`，末尾不追加换行 |
| 工作流规则 | 见 §5.3 |
| 状态净化 | 版本不符或非对象 → `null`；花名册行宽补齐 / 截断；`mappings` 要求 `fileName` 非空、`rowIndex` 有限数 |
| 指纹 | FNV-1a 32 位，按 **UTF-8 字节**；输出 `<hex>:<行数>`；同一内容不同来源必须同指纹 |

## 5. 数据、状态与持久化

### 5.1 数据目录（桌面与 CLI 共用 `platform::data_dir`）

1. `FORMATNAME_DATA_DIR`（兼容 `FNM_DATA_DIR`）→ 可写则用。
2. CLI：探测到安装版 → 复用安装版数据目录（`--isolated` 改用独立状态，`--data-dir` 显式覆盖）。
3. AppImage：`.AppImage` 所在目录的 `data/`。
4. 可执行文件同目录的 `data/`（Windows / Linux 便携版）。
5. macOS：可执行文件在 `*.app/Contents/MacOS/` 时，取**该 `.app` 所在目录**的 `data/`（不写进包内；发现旧的包内 `data/` 时复制迁移一次并保留旧目录）。
6. 系统标准路径 `com.formatname.app`（`~/Library/Application Support`、`%APPDATA%`、`$XDG_DATA_HOME` / `~/.local/share`）。
7. 兜底：临时目录（保证能启动）。

### 5.2 状态文件

```
<data dir>/workflow.json                 # WorkflowState（GUI 与 CLI 共用）
<data dir>/settings.json                 # 桌面端界面偏好（locale / theme / accent / shell）
<data dir>/rename-manifest-<epoch>.json  # 每次执行一份
<data dir>/.lock                         # 咨询锁
```

- `workflow.json` 带 `revision`（单调递增）与 `updatedAt`。写入 = 临时文件 + `rename` 原子替换 + 取 `.lock`（超时 5 s → `LOCKED`）。
- `saveState(state, expectedRevision)`：文件 `revision` 更大时返回 `CONFLICT`，前端提示并重载。
- 桌面端在窗口重新聚焦时、以及收到 `state_changed` 事件时重载状态。
- 结构版本 `STATE_SCHEMA_VERSION` 升级时必须提供 `migrateState`（两端各一份 + 夹具），旧状态只迁移不丢弃。
- Web 端：`localStorage` 保存 `WorkflowState`（含花名册内容本身）；键名保持稳定：`formatname.workflow`、`formatname.shell`、`formatname.shell.custom`、`formatname.locale` 及主题相关键。**不要改键名**（会丢用户数据）。
- 不要引入 SQLite 或任何数据库。

### 5.3 状态递进规则（`workflowRules`）

1. 启动时读取持久化状态；有效则恢复到上次 `step`，并用 `clampStepToData()` 钳制到数据支持的范围。
2. 第 1 步替换花名册：指纹不同 → 清空第 2–6 步派生状态（关键词 / 格式 / 映射），`step = 2`；**保留文件列表**。
3. 第 2 步改关键词：清空格式，`step = min(step, 3)`；**保留映射与文件列表**。
4. 第 3 步改格式：`step = min(step, 4)`；**保留文件列表与映射**（只影响生成的新名字）。
5. 第 4 步更换文件来源：清空映射，`step = min(step, 5)`。
6. 第 5 步的映射是用户手动决策的产物，只随花名册替换或文件来源更换清空 —— **本条优先于第 3、4 条**。
7. 保存时机：步骤切换与关键状态变更后防抖保存（约 300 ms）；`pagehide` / `visibilitychange` 立即 flush。
8. **重置只回退、不自动前进**（`step = min(当前步骤, 目标步骤)`）；需要前进时由调用方显式 `goTo()` / `next()`。唯一例外是第 1 步确认新花名册后落到第 2 步。

## 6. 平台、版本与产物

- **版本唯一来源 = `package.json.version`**。`scripts/sync-version.mjs` 同步 `src-tauri/tauri.conf.json` 与根 `Cargo.toml` 的 `[workspace.package].version`；前端用 Vite `define` 注入 `__APP_VERSION__`（声明在 `src/env.d.ts`），`index.html` 里的 `%APP_VERSION%` 由 `vite.config.ts` 的插件替换；Rust 用 `env!("CARGO_PKG_VERSION")`；`fmn --version` 打印 `fmn <版本>`。`pnpm check:version` 断言一致，**并检查 `index.html` 与组件模板里没有硬编码的版本号**。**不要在任何文件里硬编码版本号。**
- **identifier 统一 `com.formatname.app`**（tauri.conf、状态回退目录、CLI 探测、文档、skill）。
- **产物命名唯一来源 = `spec/release-assets.json`**（`{version}` 占位符）。`scripts/release-assets.mjs`、`scripts/release-notes.mjs` 与 `platform::release_assets`（设置页下载链接）都读这一份。
- 产物目录 `artifacts/`：`desktop/<target>/`、`cli/`，加 `manifest.json`（含每个产物的 sha256 与 md5）。命名：`FormatName_<版本>_<arch>-setup.exe`、`<arch>.dmg`、`<arch>-portable.zip`、`_amd64.deb`、`_amd64.AppImage`、`_amd64-portable.tar.gz`、`fmn-<版本>-<target>[.exe]`。
- **网页版是在线站点，不作为发布附件**：`spec/release-assets.json` 的 `web` 只有站点地址，没有文件名；Release 正文的表格里给站点链接，下载链接一栏留 `-`。
- **网页版 SEO 元信息在 `index.html` 里**：`description` / `keywords` / `canonical` / `robots` / Open Graph / Twitter Card / `SoftwareApplication` 结构化数据。规范地址固定 `https://cxh1205.github.io/FormatName/`；`public/robots.txt` 与 `public/sitemap.xml` 指向它。关键词要覆盖用户真实说法（批量重命名、一键重命名、快速重命名、自动重命名、作业重命名、花名册重命名、未交名单、辅导员工具……以及 `bulk rename` / `batch rename` / `one click rename` / `rename homework` / `missing homework list` 等英文说法）。改标题、描述或关键词后跑 `pnpm test:run`（`scripts/__tests__/seo.test.ts` 会检查这些标签是否还在）。
- Windows 只需 `pnpm tauri build`（`bundle.targets: ["nsis"]` + `target/release/FormatName.exe` 即便携版），**不要**再跑 `--no-bundle`。
- **fmn 不随桌面安装包分发**（安装包保持几 MB）；CLI 从 Release 单独下载，设置页只做引导。

## 7. fmn CLI 规范

- 命令面：`status` / `doctor` / `app` / `config` / `roster` / `keywords` / `format` / `files` / `map` / `plan` / `run` / `undo` / `verify` / `skill` / `completion` / `uninstall`。完整选项见 `spec/` 与 `fmn help`。
- 全局选项：`--json`、`--quiet`、`--no-color`、`--lang zh-CN|zh-TW|en`、`--data-dir`、`--isolated`、`--app-state`、`--config`（兼容旧名）。
- `--json` 信封：`{ ok, data | error: { code, message, hint, details }, meta: { version, stateSource, dataDir } }`。
- 退出码：`0` 成功、`1` 一般错误、`2` 用法错误、`3` 状态未就绪、`4` 计划含问题、`5` 执行部分失败、`6` 锁或权限、`7` 目标不存在、`8` 状态冲突。
- 人类输出沿用 `(n/6-步骤名)` 进度前缀；非 TTY 默认关闭颜色。
- 安全：默认 dry-run；`--yes` 才执行；两阶段改名 + manifest；`undo` 依据 manifest 且目标已存在时拒绝；不联网、不读文件内容。
- 与桌面共享状态：默认复用安装版数据目录；写共享状态必须取锁并带 `expectedRevision`。
- **skill 规范**：`skills/fmn/SKILL.md` + `references/`；frontmatter 只允许 `name` / `description` / `license` / `metadata` / `allowed-tools`；`name` 必须等于目录名；`description` 单行 ≤ 1024 字符、英文、含「做什么 + 何时用」；正文中文、≤ 约 5000 词，长内容放 `references/` 并用相对链接；正文出现的命令必须真实存在。
- `fmn skill install [--agent claude|codex|generic] [--dest <dir>] [--project] [--force]` 复制**整个目录**；`fmn skill path` 只打印路径；`fmn skill doctor` 校验 frontmatter、引用文件、内嵌版本与已安装副本哈希；`fmn skill show|print` 输出原文。内嵌用显式 `include_str!` + 测试断言覆盖 `skills/fmn/**` 全部文件。

## 8. 插件（预留，不实现）

- 只保留类型（`packages/core-ts/src/types.ts` 内的 `Plugin*`）与 Rust 骨架（`src-tauri/src/commands/plugin_bridge.rs`，**不注册到 `invoke_handler`**）；接口形状见 `spec/plugins.md`。
- 预留方向：未来用于「不同的文件名 / 文档内容检索逻辑」，接口形状为 `run(files, roster, keywords, options) -> SearchCandidate[]`（带 `signal` 与进度回调）。
- Web 端不实现插件，`capabilities.plugins` 恒 `false`；UI 不出现插件入口。
- 关键词推荐**不得**再通过插件修改；未来用 `KeywordPolicy` 开关控制（`shortNumericDigits` / `longTextLimit` / `maxColumns` / `includeDuplicateColumns` / `numbering`）。
- 状态字段用 `status: 'available' | 'planned'`，**不要**再用 `availableInV3` 这类带版本号的字段。

## 9. 界面、交互与国际化

- 外壳：顶部吸顶栏（品牌、设置、步骤导航）+ `StepTransition` 包裹当前步骤 + 底部操作栏；第 6 步不显示「下一步」。
- 步骤切换：`<Transition name="step-slide" mode="out-in">`，`translateX(±16px)` + `opacity`，180–220 ms，`cubic-bezier(0.2, 0.8, 0.2, 1)`。**不要**华丽位移或缩放。
- 桌面端统一沉浸式标题栏（`decorations: false`，窗口按钮固定右上角）；Windows WebView2 的 `backdrop-filter` 不稳定，顶栏用与 body 相同的不透明渐变。
- 第 3 步拖拽使用 `vue-draggable-plus` 的 `animation: 180`（避让动画的关键）；分隔符是列表中的独立元素，可重复、可从面板拖入。
- 第 4 步按 `capabilities.listFolder` 呈现两种形态：桌面「选择作业文件夹」（或手输路径），网页 textarea + 上传 `.txt` + 各 shell 的列文件名命令；**网页端必须明确说明浏览器不能列目录**。
- 第 5 步默认展示全部文件、待处理置顶、自然排序；提供自由命名；3.x 不出现「内容识别」开关。
- 第 6 步：桌面端显示摘要 + 执行 + 撤销本次；网页端显示 shell 切换 + 命令文本 + 回退命令。
- 主题：`tokens.css` 的 `--accent` 默认紫色，设置页可换主色、亮 / 暗 / 跟随系统；不引入 Tailwind 或组件库主题。
- **返回键与浮层**（`src/composables/useBackOverlay.ts`）：网页在手机上要能被安卓返回键「一下退出」，同时浮层打开时返回键只收起浮层。因此：
  1. **步骤锚点用 `replaceState`**（不是 `pushState`），历史里始终只留「进入本页」这一条；`#/step/N` 仍可收藏 / 分享。
  2. **浮层必须注册到返回键**：组件 `onMounted` 调 `registerOverlay(close)`，`onBeforeUnmount` 调返回的注销函数。新增浮层（弹窗、抽屉、面板）时**必须**照做，否则返回键会直接退出页面。设置面板与「如何打开终端」弹窗是现成的两个例子。
- **触摸高亮与焦点**：`global.css` 里 `html { -webkit-tap-highlight-color: transparent }` 去掉 WebKit / 安卓的点击高亮方块；**但键盘可达性不能退让**——`:focus-visible` 的焦点环必须保留（`:focus:not(:focus-visible)` 才去掉），触屏反馈靠 `.btn:active` 的按压位移。新增可点元素时不要用 `outline: none` 把 `:focus-visible` 一起干掉。
- 国际化：界面文案一律 `t('中文原文', params)`；新增文案必须同时补 `src/i18n/zh-TW.ts` 与 `src/i18n/en.ts`；语言持久化在 `formatname.locale`，默认简体中文；切换语言不改工作流状态与 URL 锚点。**不要在组件里按语言写 `if`，不要硬编码非中文文案。**
- **码不是文案**：核心返回的是码（`NO_ROSTER` / `CONFLICT_SKIPPED` / `IO` …），显示前必须走 `messageOf('block', code)` 之类的码表映射。**界面里绝不允许出现裸码** —— 曾经的故障就是底栏把 `blockReason` 直接丢给 `t()`，简体中文下显示成「NO_ROSTER」。同理，`EngineError.message` 就是码本身（`src/composables/useErrorText.ts` 负责把异常翻成文案），不要直接显示 `err.message`。
- **提交前必须检查语言**（见下方 §10 的「提交前检查语言」清单）：
  1. `pnpm check:i18n` —— 静态检查：`t()` 的 key 必须有繁中 / 英文译文、界面层不得有裸中文、码不得交给 `t()`、三份 `spec/messages/*.json` 键集合一致。
  2. `pnpm test:run` —— `src/i18n/__tests__/i18n.test.ts` 断言码表映射与三语键集合，`src/components/__tests__/i18nLeak.test.ts` 断言底栏在三种语言下都不漏裸码。
  3. 手动过一遍界面：切到 English / 繁體中文，看有没有夹带中文或英文码。
- 核心码 → 文案映射来自 `spec/messages/*.json`（三份键集合必须一致）。
- 繁中术语：文件→檔案、粘贴→貼上、剪贴板→剪貼簿、设置→設定、搜索→搜尋、默认→預設、支持→支援、程序→程式。

## 10. 测试

| 层 | 位置 | 命令 |
| :--- | :--- | :--- |
| 一致性（TS / Rust 读同一份 `spec/conformance`） | `packages/core-ts/src/__tests__/conformance.*.test.ts`、`crates/core/tests/conformance_*.rs` | `pnpm test:run` / `cargo test -p formatname-core` |
| 白盒单元 | `packages/core-ts/**`、`crates/core/src/**` | 同上 |
| platform（真实 FS、临时目录） | `crates/platform/tests/**` | `cargo test -p formatname-platform` |
| CLI 集成（`std::process::Command` 手写 harness） | `crates/cli/tests/**` | `cargo test -p fmn` |
| 引擎契约 / composables（fake engine） | `src/engine/__tests__/**`、`src/composables/__tests__/**` | `pnpm test:run` |
| 组件（只测渲染与交互） | `src/components/__tests__/**` | `pnpm test:run` |
| i18n / 码表 | `src/i18n/__tests__/**` | `pnpm test:run` |
| 发布脚本 | `scripts/__tests__/**` | `pnpm test:run` |
| 端到端（CLI 六步 + undo） | `crates/cli/tests/cli_e2e.rs` | `cargo test -p fmn` |
| 静态检查 | `scripts/check-*.mjs` | `pnpm check:*` |

硬性要求：

- 改任何核心规则 → 必须新增 / 修改 `spec/conformance` 夹具，并在两端测试里标注 case id（TS `// @case <id>`，Rust `#[case("<id>")]` 或注释）；`pnpm parity` 负责检查两端覆盖。
- 组件测试不得直接 import 纯函数库；用 fake engine 或真实 web engine。
- 测试不得依赖宿主平台（`src/test/setup.ts` 固定 UA；需要其它平台时在用例内显式指定）。
- 手动验收清单：六步走通（Web / 桌面）；刷新或重开恢复进度；桌面状态文件在程序同目录 `data/`、只读目录回退系统路径；安装时询问快捷方式；拖拽有约 180 ms 避让；网页端不出现插件入口；CLI 六步 + `undo` + 与 GUI 计划一致。

### 提交前检查语言

改动任何界面文案、码表或语言相关代码后，**提交前**按顺序过一遍：

| 步骤 | 命令 | 拦什么 |
| :--- | :--- | :--- |
| 1. 国际化静态检查 | `pnpm check:i18n` | `t()` 的 key 缺繁中 / 英文译文；界面层有没走 `t()` 的中文；**码被交给 `t()`**（裸码）；三份 `spec/messages/*.json` 键集合不一致；`error` 段漏了契约里的错误码 |
| 2. 全部前端测试 | `pnpm test:run` | 码表映射与三语键集合（`src/i18n/__tests__/i18n.test.ts`）；底栏三语都不漏裸码（`src/components/__tests__/i18nLeak.test.ts`）；检查脚本自身有效（`scripts/__tests__/check-i18n.test.ts`） |
| 3. 构建 | `pnpm build` | `vue-tsc` 类型错误（含新增的 `t()` / `messageOf()` 调用签名） |
| 4. 手动过界面 | — | 设置里切 English / 繁體中文，确认没有夹带中文、英文码或漏网的占位符 |

新增界面文案的标准流程：`t('中文原文')` → 在 `src/i18n/zh-TW.ts` 与 `src/i18n/en.ts` 各补一条 → 跑 `pnpm check:i18n`。**少补一条翻译，`check:i18n` 就会失败。**

新增核心码的标准流程：先在 `spec/messages/{zh-CN,zh-TW,en}.json` 补码 → 前端用 `messageOf(段, 码)` 映射 → 补 `src/i18n/__tests__/i18n.test.ts` 的键集合断言。

## 11. CI 与发布

- `ci.yml`（push / PR）：安装依赖 → `check:boundaries` → `check:version` → `check:parity`（含两端一致性测试）→ `check:skill` → `check:docs` → `check:i18n` → `cargo fmt --check` → `cargo clippy --workspace -- -D warnings` → `cargo test --workspace` → `pnpm test:run` → `pnpm build`。
- **Linux runner 必须先装 Tauri 的系统库**（`libwebkit2gtk-4.1-dev` / `libgtk-3-dev` / `libayatana-appindicator3-dev` / `librsvg2-dev` / `libxdo-dev` / `libssl-dev` / `libglib2.0-dev` / `pkg-config` 等），否则 `cargo` 会在 `glib-sys` 上失败（`glib-2.0 was not found in the pkg-config search path`）。**安装要带重试**：apt 镜像偶发只取到不完整的索引，会报一串「Unable to locate package」，重试一次通常就好。
- `release.yml`（`v*` 标签 + `workflow_dispatch`）：`verify` → `web`（Pages 部署）/ `desktop`（三端矩阵）/ `cli`（三端矩阵）→ `release`（组装 `artifacts/`、`manifest.json`、**产物齐全性校验**、中英双表 + MD5 的 Release 正文、草稿）。
- **流水线要能自愈瞬时故障**：`deploy-pages` 偶发拉不到产物元数据（报「No artifacts named "github-pages" were found」），用 `continue-on-error` + 一条 `if: steps.<id>.outcome == 'failure'` 的重试步骤兜底；apt 安装同理在 shell 里重试三次。失败时优先重跑失败的 job（`POST /actions/runs/<id>/rerun-failed-jobs`），不要重打标签。
- **Release 正文只有两张表**（中文 / English），不加更新要点、不加额外说明段落；表格列为「系统 / 链接 / MD5 / 备注」。MD5 从 `artifacts/` 现算，因此不再单独出校验和文件。
- 产物齐全性校验失败 → **不创建 Release**。
- Release 保持草稿，由维护者手动 Publish；`workflow_dispatch` 只演练不建 Release。
- 权限：`contents: write`、`pages: write`、`id-token: write`；并发组 `release-${{ github.ref }}`，`cancel-in-progress: false`。
- `fmn` 体积预算 ≤ 8 MB（`check:size`）；桌面安装包不得包含 `fmn`。

## 12. 提交与推送规范

- **提交信息一律中文**：`<type>: <中文描述>`，`type` 用 Conventional Commits 关键字（`chore` / `feat` / `fix` / `refactor` / `test` / `docs` / `ci` / `style` / `perf`），冒号后必须是中文。
- 标题约 50 个汉字以内、动词开头、说清「做了什么」；补充说明空一行后用 `-` 分条。
- 禁止 `update`、`fix bug`、`wip`、`修改`、`提交` 这类无信息量描述；不要中英混杂半句英文。
- 中文与英文技术名词之间留空格，代码标识符用反引号：`feat: 可拖拽格式编排（vue-draggable-plus，animation: 180）`。
- 一个提交只做一件事；涉及规则变更的提交必须同时改 `spec/` 与两端测试，并在正文列出受影响的 case id。
- **提交前检查语言**：改过界面文案、码表或语言相关代码，提交前必须跑 `pnpm check:i18n` 与 `pnpm test:run`（完整清单见 §10「提交前检查语言」）。**界面里出现裸码（`NO_ROSTER` 之类）属于必须拦截的低级错误，不允许合入。**
- 不 amend 已推送的提交，不 force-push，`master` 只快进；除维护者明确要求外不推送其它分支；标签只在发布流程里创建，且只推本次标签。

## 13. 常见任务速查

**加一条核心规则**（例：新的匹配边界）
1. 改 `spec/<area>.md` 写清规则；2. 在 `spec/conformance/<area>.json` 加 case（含反例）；3. 改 `packages/core-ts`；4. 改 `crates/core`；5. 两端测试标注 case id；6. `pnpm parity` + `pnpm test:run` + `cargo test`；7. 记 `docs/CHANGELOG.md`。

**加一个 CLI 命令**
1. `spec/engine-contract.md` 之外先确认是否需要新引擎能力（需要则先加契约）；2. `crates/cli/src/commands/<name>.rs`；3. 注册到命令表与 `help`；4. 退出码与 `--json` 信封；5. `crates/cli/tests/` 加集成测试；6. 若 skill 需要提及，更新 `skills/fmn/SKILL.md` 并跑 `check:skill`。

**加一种 shell**
1. `spec/shell-commands.md` 写引用规则；2. 加 `spec/conformance/shell-commands.json` case；3. 两端实现；4. 前端 shell 菜单与 `defaultShellFor`；5. 三语标签。

**改产物名或新增产物**
1. 只改 `spec/release-assets.json`；2. `scripts/release-assets.mjs` / `release-notes.mjs` 跟随；3. `scripts/__tests__` 更新；4. README×3 的下载表；5. `pnpm check:docs`。

**加一种界面语言**
1. `src/i18n/<locale>.ts` 全量补键；2. `spec/messages/<locale>.json`；3. `LOCALES` 注册；4. `src/i18n/__tests__` 的键集合断言；5. README 对应语言文件。

## 14. 迁移期例外（已结束）

3.1.1 的双引擎重构已经完成，仓库里**不再有**旧路径（`src/lib/*` 的纯函数、Node 版 `cli/`、`pluginHost.ts`、`PluginMarket.vue`）。

- 本文件描述的就是**现状**，不再是「目标态」；与代码不一致时以代码为准，并顺手回写本文件。
- 本地 `upgrade/UPGRADE-MANUAL.md` 是一次性迁移计划，**不入库**；它只对还在做这次重构的维护者有效。
- 其它贡献者克隆仓库时，直接按本文件实现，不必知道有过这次迁移。
