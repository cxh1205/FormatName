# FormatName 开发计划

本文记录版本路线与实现顺序。当前仓库是 **v3.1（GUI + fmn CLI）**，六步工作流、三语界面与命令行工具均已落地；后续重点是安装器集成、签名与插件运行时。

## 一、当前版本：v3.0（GUI 基础版）

六步工作流已经跑通，桌面（Tauri 2）与网页（纯浏览器）共用同一份前端：

- 第 1 步 花名册：`.xlsx` / `.xls` / `.csv` 上传、CSV 粘贴、Excel 内容粘贴（优先 `text/html`）；花名册必须是表格，不再接受 `.txt`。
- 第 2 步 关键词：列统计（非空率、唯一值、重复组）与**可插拔推荐策略**（内置：号码 > 姓名 > 其余无重复列，短数字序号 / 日期 / 长文本跳过；插件可替换）。
- 第 3 步 格式：字段与分隔符独立拖拽，`animation: 180`，Windows WebView2 走 fallback 拖拽。
- 第 4 步 列文件名：桌面选文件夹；网页粘贴文件名列表或上传 `.txt`，并提供各 shell 的「列出文件名」命令。
- 第 5 步 映射：默认展示全部文件，待处理置顶，自然排序；键盘外的手动映射 / 自由命名。
- 第 6 步 执行：桌面直接重命名并写 manifest；网页生成命令，支持 PowerShell / CMD / Git Bash / macOS Bash / Linux Bash，选择会被记住。
- 其他：状态持久化（桌面统一放程序同目录 `data/`，不可写时回退系统路径；网页 localStorage）、URL 锚点 `#/step/N`、吸顶导航、主题与亮暗模式、插件宿主骨架。

## 二、v3.0.x 打磨（短期）

1. 三端安装包实机验证：程序同目录 `data/`、只读目录回退、安装时快捷方式选择。
2. 打包体积优化：`xlsx` 已按需加载，继续压缩首屏。
3. 文档与样例完善：README 的样例文件、常见问题、macOS 未签名提示。
4. 补充真实文件系统的端到端测试（Rust 侧 rename 的两阶段改名已有单元测试向量）。

## 三、v3.1：`fmn` CLI ✅ 已实现

> 已按本节草案落地：`src/cli/` + `vite.cli.config.ts` + `scripts/build-cli-binary.mjs`，产物为 Node SEA 单文件可执行程序。
> 与草案的差异见 3.5：未新建 Rust crate，而是直接复用 TS 纯函数。

### 3.1 目标

- 一个可独立运行的命令行工具 `fmn`，覆盖**同样的六步全流程**。
- 支持 Windows / macOS / Linux 三端，可单独下载；安装版安装包里自带，安装时可选择是否安装 CLI。
- 进度提示像「激活 Python 环境」那样简短明确，例如：

  ```
  (1/6-传花名册) 已读取 42 行，来源 roster.xlsx
  (2/6-选关键词) 推荐：姓名 → 学号
  (3/6-排新格式) 当前格式：{姓名}_{学号}
  (4/6-列文件名) 51 个文件
  (5/6-对新旧名) 自动匹配 47，待处理 4
  (6/6-改文件名) 生成 51 条命令，执行前请确认
  ```

- 自带 `help` 与一份 **skill**：AI 可以读取/安装 skill，按引导完成六步，并按语义直接执行若干步（例如选关键词、排好命名顺序），最后由用户确认方案。

### 3.2 命令设计（草案）

```
fmn                          # 六步向导（默认入口）
fmn status                   # 查看当前进度与数据摘要
fmn step <1-6>               # 直接进入某一步
fmn roster <file>            # 导入花名册（xlsx / csv）
fmn keywords --set 姓名,学号  # 指定关键字与优先级
fmn format --segments 姓名:_:学号
fmn files --folder .         # 列目录（桌面能力）
fmn map --auto | --set 文件=行号 | --custom 文件=新名
fmn run --dry-run | --yes    # 生成方案 / 执行
fmn help
fmn skill show               # 输出内置 skill 原文
fmn skill install [--dest <dir>]
```

- 所有命令支持 `--json`，供脚本与 AI 消费结构化结果。
- `run` 默认 dry-run，必须显式 `--yes` 才真正改文件；删除/覆盖类操作永不默认执行。
- 状态文件沿用 `WorkflowState`（与 GUI 相同结构），默认读取用户目录（也可 `--config <path>` 或 `FNM_CONFIG` 指定），便于与桌面版互通。

### 3.3 三端与安装

| 平台 | 独立下载 | 安装包集成 |
|---|---|---|
| Windows | `fmn-windows-x64.exe`（单个 `fmn.exe`） | NSIS 安装器增加「安装命令行工具并加入 PATH」可选组件 |
| macOS | `fmn-macos`（单个可执行文件） | `.app` 内附带二进制，安装时可选创建 `/usr/local/bin/fmn` 链接 |
| Linux | `fmn-linux-x64`（单个可执行文件） | `.deb` 安装到 `/usr/bin/fmn`；AppImage 旁附 `fmn` |

### 3.4 skill 与 AI 协作

- 仓库内新增 `skills/fmn/SKILL.md`，描述：六步流程、命令清单、状态文件位置、安全约束（先 dry-run、用户确认后才 `--yes`）。
- `fmn skill show` 直接输出原文；`fmn skill install` 复制到常见 agent skills 目录（如 `~/.config/agents/skills/`、项目内 `.agents/skills/`）。
- AI 使用路径：读取 skill → `fmn status --json` 获取进度 → 按需执行 `roster / keywords / format / files / map` → 展示 `fmn run --dry-run` 的行级差异 → 用户确认后 `fmn run --yes`。
- AI 可以调用用户已安装的内容识别插件来「按文件内容找学生」，把候选映射写回 `fmn map`，最终方案仍由用户确认。

### 3.5 与现有代码的复用

- 领域逻辑目前是 TypeScript（`matching`、`naming`、`renamePlan`、`keywordStrategy`、`naturalSort`、`workflowRules`、`roster`、`keywords`）。
- `fmn` 直接 import 这批纯函数（`src/cli/**` → `src/lib/**`），只新增了命令行 / 文件系统 / 配置三块适配器；不再为 CLI 新建 Rust crate。
- 状态契约继续以 `src/lib/types.ts` 为唯一事实来源，CLI 的 `FmnConfig.state` 直接复用 `WorkflowState`，经 `sanitizeWorkflowState` 净化。

### 3.6 里程碑

- **M1**：状态文件互读 + `fmn status / help`（只读，能读懂 GUI 的进度）。
- **M2**：六步向导与括号进度，`--dry-run` 输出命名方案。
- **M3**：skill 打包、`fmn skill show/install`，完成一次 AI 驱动的全流程演示。
- **M4**：接入插件内容匹配（依赖 v3.1 的插件运行时），支持「按内容找学生」。
- **M5**：三端独立包与安装器可选组件，CI 产出与文档。

### 3.7 风险

- **逻辑双实现漂移**：TS 与 Rust 各写一份匹配算法容易分叉，必须用黄金测试向量约束。
- **安装器权限**：Windows PATH 写入、macOS `/usr/local/bin` 链接、Linux `/usr/bin` 都需要安装器权限与回滚策略。
- **安全边界**：CLI 能直接改文件，必须默认 dry-run、保留 manifest、拒绝路径穿越；禁止网络请求的约束保持不变。

## 四、v3.2：国际化（i18n）✅ 已在 3.0.1 实现

### 4.1 目标

界面支持三种语言，首批覆盖 **简体中文 / 繁体中文 / English**：

- 默认简体中文，可在设置中切换为繁体中文 / English；选择持久化到 `formatname.locale`，刷新与重启后保持；
- 用户可在设置中切换，选择持久化到 `formatname.locale`，刷新与重启后保持；
- 切换语言不刷新页面、不清空工作流状态、不改变 URL 锚点。

### 4.2 范围与边界

| 内容 | 是否翻译 |
|---|---|
| 步骤标题、按钮、提示、错误信息、终端引导 | 是 |
| README、发布说明、安装器可选组件文案 | 是（至少英文版） |
| 命令文本、路径、状态文件字段、日志键名 | 否 |
| 用户数据（花名册表头、文件名、自定义名称） | 否 |
| 插件 manifest 的 `name` / `description` | 插件自带本地化字段，缺失时回退原文 |

### 4.3 实现方式（建议）

- 不引入大而全的 i18n 框架，沿用现有「薄核心」风格：`src/i18n/` 下按语言放字典，`useI18n()` 提供 `t(key, params)` 与 `locale`。
- key 采用 `step1.title`、`mapping.pending` 这类稳定命名，字典类型由 TS 约束，缺 key 在编译期报错。
- 复数与日期用 `Intl`（`Intl.PluralRules` / `Intl.DateTimeFormat`），不要手写 if/else。
- `<html lang>` 随 locale 更新；命令面板、终端引导、插件市场都要走同一套 `t()`。
- 繁体中文需要独立术语表，不能直接简繁字符转换：
  - 文件 → 檔案，粘贴 → 貼上，剪贴板 → 剪貼簿，删除 → 刪除，设置 → 設定，搜索 → 搜尋，默认 → 預設，支持 → 支援，程序 → 程式。

### 4.4 迁移步骤

1. **抽文案**：把 `src/**` 里的中文界面文案收进 `zh-CN` 字典，先保持行为不变。
2. **接入 `t()`**：组件与 composables 改用 `t()`；命令文本、状态字段保持原样。
3. **切换与持久化**：设置面板增加语言选项，写入 `formatname.locale`，同步 `<html lang>`。
4. **补翻译**：完成 `zh-TW` 与 `en`，并做一次人工审校（尤其是错误提示与命令引导）。
5. **防回归**：加一条 CI 检查，禁止组件/模块里出现裸中文界面字符串（注释与测试除外）。
6. **CLI 对齐**：`fmn --lang zh-CN|zh-TW|en`，`fmn help` 与 skill 输出跟随语言；术语与 GUI 保持一致。

### 4.5 验收

- 三种语言下六步都能走通，按钮、提示、错误、终端引导全部已翻译，无「中英混排」。
- 切换语言后当前步骤、已选关键词、格式与映射不变。
- 刷新/重开应用后语言保持不变；系统语言变化时仅在「跟随系统」模式下生效。
- 插件市场里第三方文案缺失本地化时安全回退，不出现空白。

### 4.6 风险

- **漏译与硬编码**：文案分散在组件内会让漏译难发现，必须先抽 key 再加语言。
- **繁简差异**：自动转换会产出「檔案」之外的错误用词，需要术语表与人工校对。
- **CLI 与 GUI 双份文案**：`fmn` 也需要同一套术语，建议共享 JSON 字典，由构建脚本生成两端资源。
- **命令与提示混淆**：翻译时不要动命令文本、路径与状态字段，否则会改变实际执行结果。
