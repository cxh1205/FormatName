# 更新日志

本文件遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 的分类约定，
版本号遵循 [语义化版本](https://semver.org/lang/zh-CN/)。

约定：

- 版本号即 `package.json.version`（当前 **3.1.2**），唯一来源；文档里出现的版本号以它为准。
- 分类沿用 Keep a Changelog：**新增 / 变更 / 修复 / 移除 / 其它**。
- 条目写「做了什么」与「对用户的影响」，不写提交号。
- 涉及领域规则的行为变更，权威描述在 `spec/`，这里只做摘要。

---

## [未发布]

### 修复

- **简体中文界面漏出英文码**：底部状态栏把阻塞原因（`NO_ROSTER` / `NO_KEYWORD` …）**码**直接交给翻译函数，简体中文下原样显示成 `NO_ROSTER`。现改为按 `spec/messages/*.json` 的 `block` 段映射成「还没有花名册」等当前语言的文案。
- **异常提示漏出英文码**：选文件夹、解析花名册、执行 / 回退重命名失败时，界面显示的是 `EngineError.message`——而它**就是码本身**（`IO` / `NOT_FOUND` / `INVALID_INPUT`），于是出现「选择文件夹失败：IO」这类半中半英的提示。现统一由 `src/composables/useErrorText.ts` 翻成当前语言的文案。
- **切到英文 / 繁中后仍有中文夹带**：第 1、3、4、5、6 步的提示语、示例占位符、非法字符说明与「如何打开终端」弹窗此前是写死的中文，英文界面下不会被翻译；现已全部改走 `t()`，并补齐繁体中文与英文译文（新增 54 条）。核心自动生成的占位表头「第 N 列」改由 `headerLabel()` 按语言显示。

### 新增

- **`pnpm check:i18n` 国际化静态检查**（`scripts/check-i18n.mjs`）：提交前拦住四类低级错误——`t()` 的 key 缺繁中 / 英文译文、界面层出现没走 `t()` 的中文、**码被交给 `t()`**、三份 `spec/messages/*.json` 键集合不一致（含 `error` 段漏掉契约里的错误码）。已接入 `ci.yml` 与 `release.yml`。
- **回归测试**：`src/components/__tests__/i18nLeak.test.ts` 断言底栏在简体中文 / English / 繁體中文下都不出现裸码；`src/i18n/__tests__/i18n.test.ts` 断言码表映射与三份码表的键集合一致；`scripts/__tests__/check-i18n.test.ts` 断言检查脚本本身有效。
- **维护文档补「提交前检查语言」清单**：`AGENTS.md` §9 / §10 / §12 写清「码不是文案」的规则与提交前的四步检查（`check:i18n` → `test:run` → `build` → 手动切语言过一遍界面）。

### 其它

- **`src/i18n/` 拆分**：`locale.ts` 单独管语言状态，`messages.ts` 管码表映射，`index.ts` 管界面文案翻译；`t()` 遇到「像码的 key」会兜底回码表，即使误用也不会把裸码甩给用户。
- **引擎层不再产出中文**：`copyText` 失败改为抛 `EngineError('IO')`（码），文案由界面给；桌面端「选择作业文件夹」的系统对话框标题跟着当前语言走。

---

## [3.1.2]

### 新增

- **网页版 SEO 元信息**：`index.html` 补齐 `description` / `keywords` / `canonical` / `robots`，并加上 Open Graph、Twitter Card 与 `SoftwareApplication` 结构化数据（JSON-LD）。关键词覆盖「批量重命名 / 一键重命名 / 快速重命名 / 自动重命名 / 批量改名 / 作业重命名 / 花名册重命名 / 未交名单 / 辅导员工具 / 学委工具 / 班长工具」等中文说法，以及 `bulk rename` / `batch rename` / `one click rename` / `rename homework` / `missing homework list` 等英文说法。站点标题从「FormatName」改成「FormatName — 花名册批量重命名作业文件｜一键重命名工具」。
- **`public/robots.txt` 与 `public/sitemap.xml`**：告诉搜索引擎「可以收录」并给出唯一的规范地址（`https://cxh1205.github.io/FormatName/`）。
- **返回键与浮层的联动**（`src/composables/useBackOverlay.ts`）：浮层打开时压一条历史，返回键先收起浮层；浮层自己关闭时把那条历史还回去，不留多余条目。设置面板与「如何打开终端」弹窗都接入了。

### 变更

- **步骤锚点不再压历史**：六步工作流的 URL 锚点由 `pushState` 改为 `replaceState`（`src/composables/useWorkflow.ts`）。此前每换一步就多一条历史记录，安卓返回键要按好几次才能退出页面；现在历史里始终只留「进入本页」这一条，返回键一下就退出。锚点本身照旧跟随当前步骤，仍然可以直接收藏或分享某一步的链接。
- **版本号改为构建注入**：`vite.config.ts` 从 `package.json.version` 读出版本，注入前端常量 `__APP_VERSION__`，并把 `index.html` 里的 `%APP_VERSION%` 占位符替换成真实版本。界面右上角的版本号与结构化数据里的 `softwareVersion` 都不再硬编码（此前界面里写死的是 `3.1.0`，与实际版本并不一致）。

### 修复

- **安卓返回键要按很多次才能退出**：根因是每换一步就 `pushState` 一次历史，用户得把六步的历史逐条退回去才能离开页面。现已改为 `replaceState`，返回键一下即退出；若有浮层打开，则先收起浮层再退出。
- **弹窗打开时返回键直接退出页面**：设置面板、「如何打开终端」弹窗打开时按返回键，现在先收起弹窗，而不是把用户直接带出页面。
- **WebKit 触摸高亮**：去掉 Android / WebKit 默认的点击高亮方块（`-webkit-tap-highlight-color: transparent`），深色主题下不再闪灰蓝块。键盘可达性不受影响：`:focus-visible` 的焦点环仍然保留，鼠标 / 触屏点击不画焦点环；触屏按压另有 `:active` 下沉反馈。

### 其它

- **无障碍细节**：新增 `:focus:not(:focus-visible) { outline: none }`，焦点环只留给键盘操作；`@media (hover: none)` 下按钮按压额外加一点缩放，替代被移除的触摸高亮。
- **`src/env.d.ts`**：声明构建注入的 `__APP_VERSION__` 常量，类型检查与测试环境共用同一份定义。

---

## [3.1.1]

### 新增

- **Rust 命令行工具 `fmn`**：`crates/cli`（crate 名 `fmn`）用 clap 实现，命令面覆盖 `status` / `doctor` / `app` / `config` / `roster` / `keywords` / `format` / `files` / `map` / `plan` / `run` / `undo` / `verify` / `skill` / `completion` / `uninstall`（唯一来源 `spec/cli-commands.json`）。替代 3.1.0 的 Node 版 CLI，目标机器不再需要 Node 运行时。
- **crate 分层**：`crates/core`（`formatname-core`，纯逻辑）、`crates/platform`（`formatname-platform`，全部 IO 与平台差异）、`crates/cli`（`fmn`）。桌面端的领域规则从 TypeScript 迁到 Rust，`src-tauri` 退成薄命令层（只做参数转换 + 调用两个 crate）。
- **双引擎契约**：`src/engine/contract.ts` 定义 `Engine` 接口、7 个能力位（`listFolder` / `executeRename` / `undoRename` / `pickFolder` / `cliGuide` / `sharedState` / `plugins`）与 8 个错误码。两套实现：网页端 `src/engine/web/index.ts`（转调 `@formatname/core-ts`），桌面端 `src/engine/desktop/index.ts`（Tauri IPC）。两端方法集一致，全部返回 `Promise`。
- **工作流规则进引擎**：`engine.evaluate(state)` 一次返回 `{ blockReason, canAdvance, furthestReachable, clampedStep }`；`resetAfterRosterChange` / `resetAfterKeywordChange` / `resetAfterFormatChange` / `resetAfterFileSourceChange` / `sanitizeState` 同为引擎能力，网页端与桌面端不再各算各的。
- **设置页的 fmn 引导**：桌面端设置页新增「命令行 fmn」区块（`src/components/CliGuide.vue`），显示是否检测到已安装的桌面版、版本、下载入口、安装命令与自检提示；只做引导，不做静默下载与自动安装。网页端不渲染该区块。
- **桌面端状态重载与 `state_changed` 事件**：窗口重新聚焦、或别的进程写盘后，桌面端重新载入状态，避免把 `fmn` 的改动覆盖掉（事件名 `formatname://state-changed`）。
- **spec-first 一致性夹具**：`spec/conformance/*.json`（13 个 area）成为规则的可执行来源；两端测试读同一份 JSON 并标注 case id（TypeScript `// @case <id>`、Rust `#[case("<id>")]`），`pnpm parity` 做双向覆盖核对。
- **独立 CLI 产物与产物清单**：四条 CLI 产物（Windows / macOS Apple Silicon / macOS Intel / Linux）各一份 `fmn-<版本>-<target>`，产物命名统一由 `spec/release-assets.json` 给出（桌面安装版 / 便携版 / CLI 共 13 条）；`scripts/release-assets.mjs` 负责归位与**产物齐全性校验**（缺一个或多一个都以非 0 退出码结束，产物不齐就不创建 Release），并生成 `manifest.json`（含每个产物的 sha256 与 md5）。`scripts/check-size.mjs` 卡住 `fmn` ≤ 8 MB 的体积预算。
- **Release 正文只有中英双表**：表格列为「系统 / 链接 / MD5 / 备注」，每个产物的 MD5 从产物目录现算，因此不再单独出校验和文件；网页版是在线站点，不作为发布附件，表格里只给站点链接。
- **Windows 安装包支持三语**：NSIS 安装程序内置简体中文 / 繁體中文 / English，并在安装前弹出语言选择框；打包目标固定为 `nsis`（不再额外产出 MSI）。
- **CLI 集成测试**：`crates/cli/tests/` 用 `std::process::Command` 手写 harness，覆盖六步流程、`undo` 与 JSON 信封。

### 变更

- **关键词推荐改为 `KeywordPolicy`**：号码类 → 姓名类 → 其余唯一列；阈值（`shortNumericDigits` 默认 3、`longTextLimit` 默认 24）与开关（`maxColumns`、`includeDuplicateColumns`、`numbering`）统一收敛到 `KeywordPolicy`，不再有可插拔的推荐策略。
- **目录结构归位**：前端规则实现收进 `src/engine/`（`contract.ts` + `web/` + `desktop/` + `shared/`），纯 UI 工具归 `src/lib/ui/`，界面文案与码表映射归 `src/i18n/`；旧的 `src/lib/*` 规则实现全部删除。
- **状态结构版本升到 2**：`STATE_SCHEMA_VERSION = 2`（取代 `WORKFLOW_VERSION = 1`），新增 `revision` 与 `updatedAt` 两个字段；v1 状态先经 `migrateState` 迁移再净化，旧状态**只迁移不丢弃**。
- **花名册指纹改按 UTF-8 字节计算**：FNV-1a 32 位由「按 UTF-16 码元」改为「按 UTF-8 字节」。**这是行为变更**：旧状态里的指纹全部失效，重新导入同一份花名册会被判为「已更换」，从而清空第 2–6 步的派生状态（关键词 / 格式 / 映射）；**文件列表不受影响**。
- **花名册数值与日期的输出规则**：数字单元格输出数值本身（数字 `1` 即使显示为 `001` 也输出 `1`），文本单元格的 `001` 保留前导零；日期按序列值换算（`2024-01-01` 这类文本仍原样保留）；错误值输出 `#N/A` 等错误码文本，不再是空串。
- **文件名长度按 Unicode 码点截断到 120**（此前按 UTF-16 单元，120 个 emoji 会被截断）。
- **核心不再产出文案**：阻塞原因、推荐理由、计划问题、失败原因一律返回码，文案由外壳按 `spec/messages/{zh-CN,zh-TW,en}.json` 映射。
- **第 5 步中文文件名排序改为码点序**（此前是拼音序），保证网页端、桌面端与 CLI 三处顺序完全一致。
- **状态写盘改为带 `revision` 的原子写**：写入前取 `.lock`（5 秒超时 → `LOCKED`），临时文件 + `rename` 原子替换；`saveState` 发现文件里的 `revision` 更新时返回 `CONFLICT`，前端提示并重载，GUI 与 CLI 不再互相覆盖。
- **`fmn` 与桌面端共用状态文件**：CLI 默认复用已安装桌面版的数据目录与 `workflow.json`（`--isolated`、`--data-dir`、`--app-state` 可覆盖）；`--json` 信封为 `{ ok, data | error, meta: { version, stateSource, dataDir } }`。
- **应用标识符统一为 `com.formatname.app`**（`tauri.conf`、状态回退目录、CLI 探测、文档、skill 一致）。

### 修复

- **状态净化可复现**：格式段 `id` 兜底由 `Math.random()` 改为确定性生成（`kind-原始下标`），同一份输入净化两次结果相同，可以做跨语言一致性断言。
- **状态净化不再丢弃自定义名称的映射**：`mappings[].rowIndex` 必须是有限数并向零截断；`rowIndex = -1`（该文件用自定义名称）是合法值，不再被丢弃。
- **阻塞原因统一为码**：第 4 步无文件时，网页端与桌面端都返回 `NO_FILES`，两条细分文案由外壳按 `fileSource.mode` 决定（此前核心直接返回中文文案）。
- **`canAdvance` 语义修正**：第 6 步恒为 `false`（此前返回 `true`），「有没有下一步」与「能不能前进」不再混淆。
- **`updatedAt` 形状校验**：不是 ISO 8601 形状（`YYYY-MM-DDTHH:mm:ss`，可选 1–9 位小数秒与时区）时回退成空串；合法值原样保留，不改写时区表示。

### 移除

- **旧 Node 版 CLI**：`cli/` 目录与 Node SEA 打包链路（`pnpm build:cli`）全部删除，`fmn` 改为 Rust 原生实现。
- **旧 `src/lib` 规则实现**：`src/lib/*` 下的纯函数（匹配 / 命名 / 计划 / 关键词策略 / 工作流规则 / 状态净化）全部迁走，`src/lib/` 现在只剩 `ui/`（纯 UI 工具）。
- **`availableInV3` 字段**：带版本号的能力字段全部删除，改用 `status: 'available' | 'planned'`。
- **关键词策略注册表**：可插拔的推荐策略、以及「用插件改关键词」的入口一并删除。

### 其它

- **静态检查脚本成体系**：`scripts/` 下新增 `check-boundaries.mjs`（架构边界）、`check-version.mjs`（版本一致）、`check-parity.mjs`（夹具覆盖）、`check-skill.mjs`（skill 规范）、`check-docs.mjs`（文档与产物名）、`check-size.mjs`（`fmn` 体积）、`run-parity.mjs`（`pnpm parity` 入口），CI 里逐项执行。
- **发布脚本**：新增 `release-assets.mjs`（归位 / 齐全性校验 / manifest）、`release-notes.mjs`（中英双表 Release 正文）、`release-local.mjs`（本地演练整条发布流程）。
- **版本唯一来源**：`package.json.version`；`scripts/sync-version.mjs` 把它同步到 `src-tauri/tauri.conf.json`、根 `Cargo.toml` 的 `[workspace.package].version`、`src-tauri/Cargo.toml`、`packages/*/package.json` 与 `skills/fmn/SKILL.md` 的 `metadata.version`；前端用 Vite `define` 注入，Rust 用 `env!("CARGO_PKG_VERSION")`，`fmn --version` 打印 `fmn <版本>`。

---

## [3.1.0]

### 新增

- **`fmn` 命令行工具**（3.1.1 已由 Rust 版取代）：覆盖六步流程，各步可分别 `roster` / `keywords` / `format` / `files` / `map`，也可一条命令完成；`status` 依据当前进度提示下一步命令。
- `keywords --list --json` 输出列统计与内置推荐；`format --preset`（`all` / `name_id` / `id_name` / `name` / `id`）与 `format --custom "{姓名}-{学号}"`。
- `run --dry-run` 生成方案与命令文本（默认），`run --yes` 真正执行并写 manifest；改名走两阶段避免互换撞名。
- `config` 输出配置与状态文件路径；`help`、`skill show/install`、`uninstall`（自我卸载）。
- 打包为 Node SEA 单文件可执行程序（Windows `fmn.exe` / macOS、Linux `fmn`），CI 在三平台矩阵各产出一份并附加到 Release；**不随桌面安装包分发**。

### 变更

- 第 2 步关键词推荐：所有无重复值的列默认自动勾选，不再限制 3 列；号码类优先，姓名类次之，其余唯一列一并勾选。

---

## [3.0.1]

### 新增

- 设置面板新增语言选择：**简体中文 / 繁體中文 / English**，选择写入本地存储，重启后保持；`<html lang>` 同步更新。
- 轻量 i18n：以简体中文原文为 key，繁体与英文维护对照表，支持 `{count}` 占位符；未知文案自动回退中文。
- 六步名称、顶部导航、设置面板、文件来源、关键词统计、格式编排、映射队列、命令面板与回退区域的界面文案接入三语。

### 变更

- 统一使用「关键词」表述（不再出现「关键字」）。
- 六步名称全项目统一为四字：传花名册 / 选关键词 / 排新格式 / 列文件名 / 对新旧名 / 改文件名。

---

## [3.0.0]

首个 3.0 正式版本：从花名册到统一命名，桌面与网页共用一份前端。

### 新增

- **六步工作流**：传花名册 → 选关键词 → 排新格式 → 列文件名 → 对新旧名 → 改文件名，步骤间带 180–220ms 过渡，状态持久化并支持回到前面的步骤修改。
- **花名册**：支持 `.xlsx` / `.xls` / `.csv` 上传、CSV 粘贴、Excel 内容粘贴（优先 `text/html` 还原列位），表格预览支持切换首行是否为表头。
- **格式编排**：字段与分隔符可整块拖动、可从下方面板拖入（指针拖拽 + 180ms 避让），实时预览会如实保留末尾分隔符。
- **文件来源**：桌面端可选目录或手输路径并校验；网页端粘贴列表、上传 `.txt`，并提供 PowerShell / CMD / Git Bash / macOS / Linux 的列文件名命令。
- **新旧名映射**：默认展示全部文件、待处理置顶、自然排序；重名自动加 `(1)(2)` 编号，支持自由命名与重复提醒。
- **执行与回退**：桌面端直接重命名并写 manifest；网页端生成对应 shell 的重命名命令，并提供可展开的回退命令。
- **桌面体验**：沉浸式无边框标题栏，窗口按钮固定在右上角；数据统一写在程序同目录 `data/`（不可写时回退系统路径）；NSIS 安装时可选择保留桌面 / 开始菜单快捷方式。
- **主题**：紫色主色可换，亮 / 暗 / 跟随系统；顶部步骤导航支持直达可达步骤。

### 已知限制

- 内容识别尚未实现，3.0 仅基于文件名匹配；插件市场只做接口展示。
- 系统文件夹选择框只能返回路径，无法读取框内已打开的文件；可在应用内手动输入路径。
- 桌面端回退依赖本次会话的执行结果，重启后不自动读取历史 manifest。
- 安装包未签名，macOS / Windows 可能提示未知开发者。

---

## 2.x

2.x 是更早的浏览器端实现，发布过的版本如下（只记版本，不展开条目）：

| 版本 | 发布日期 |
| :--- | :--- |
| 2.0.0 | 2022-03-28 |
| 2.1.1 | 2022-03-30 |
| 2.2.2 | 2022-03-30 |
| 2.3.1 | 2022-03-31 |
| 2.3.2 | 2022-03-31 |
| 2.4.0 | 2022-04-03 |
| 2.5.0 | 2022-05-20 |
| 2.6.0 | 2022-05-21 |
| 2.6.2 | 2022-06-13 |
| 2.6.4 | 2022-06-25 |
