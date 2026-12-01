# FormatName 开发计划

本文记录版本路线与实现顺序。当前仓库是 **v3.0 GUI 基础版**，下一步目标是把同一套流程做成命令行工具 `fmn`。

## 一、当前版本：v3.0（GUI 基础版）

六步工作流已经跑通，桌面（Tauri 2）与网页（纯浏览器）共用同一份前端：

- 第 1 步 花名册：`.xlsx` / `.xls` / `.csv` 上传、CSV 粘贴、Excel 内容粘贴（优先 `text/html`）；花名册必须是表格，不再接受 `.txt`。
- 第 2 步 关键字：列统计（非空率、唯一值、重复组）与**可插拔推荐策略**（内置：姓名 > 学号 > 重复率为 0 的列；插件可替换）。
- 第 3 步 格式：字段与分隔符独立拖拽，`animation: 180`，Windows WebView2 走 fallback 拖拽。
- 第 4 步 文件清单：桌面选文件夹；网页粘贴文件名列表或上传 `.txt`，并提供各 shell 的「列出文件名」命令。
- 第 5 步 映射：默认展示全部文件，待处理置顶，自然排序；键盘外的手动映射 / 自由命名。
- 第 6 步 执行：桌面直接重命名并写 manifest；网页生成命令，支持 PowerShell / CMD / Git Bash / macOS Bash / Linux Bash，选择会被记住。
- 其他：状态持久化（桌面 appDataDir / 便携 data/、网页 localStorage）、URL 锚点 `#/step/N`、吸顶导航、主题与亮暗模式、插件宿主骨架。

## 二、v3.0.x 打磨（短期）

1. 三端安装包实机验证：便携模式、只读目录回退、安装版不写程序目录。
2. 打包体积优化：`xlsx` 已按需加载，继续压缩首屏。
3. 文档与样例完善：README 的样例文件、常见问题、macOS 未签名提示。
4. 补充真实文件系统的端到端测试（Rust 侧 rename 的两阶段改名已有单元测试向量）。

## 三、v3.1：`fmn` CLI

### 3.1 目标

- 一个可独立运行的命令行工具 `fmn`，覆盖**同样的六步全流程**。
- 支持 Windows / macOS / Linux 三端，可单独下载；安装版安装包里自带，安装时可选择是否安装 CLI。
- 进度提示像「激活 Python 环境」那样简短明确，例如：

  ```
  (1/6-花名册) 已读取 42 行，来源 roster.xlsx
  (2/6-关键字) 推荐：姓名 → 学号
  (3/6-格式) 当前格式：{姓名}_{学号}
  (4/6-文件清单) 51 个文件
  (5/6-映射) 自动匹配 47，待处理 4
  (6/6-执行) 生成 51 条命令，执行前请确认
  ```

- 自带 `help` 与一份 **skill**：AI 可以读取/安装 skill，按引导完成六步，并按语义直接执行若干步（例如选关键字、排好命名顺序），最后由用户确认方案。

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
- 状态文件沿用 `WorkflowState`（与 GUI 相同结构），默认读取平台标准路径，也可 `--state <path>` 指定，便于与桌面版互通。

### 3.3 三端与安装

| 平台 | 独立下载 | 安装包集成 |
|---|---|---|
| Windows | `fmn-windows-x64.zip`（单个 `fmn.exe`） | NSIS 安装器增加「安装命令行工具并加入 PATH」可选组件 |
| macOS | `fmn-macos-{arm64,x64}.tar.gz` | `.app` 内附带二进制，安装时可选创建 `/usr/local/bin/fmn` 链接 |
| Linux | `fmn-linux-x64.tar.gz` | `.deb` 安装到 `/usr/bin/fmn`；AppImage 旁附 `fmn` |

### 3.4 skill 与 AI 协作

- 仓库内新增 `skills/fmn/SKILL.md`，描述：六步流程、命令清单、状态文件位置、安全约束（先 dry-run、用户确认后才 `--yes`）。
- `fmn skill show` 直接输出原文；`fmn skill install` 复制到常见 agent skills 目录（如 `~/.config/agents/skills/`、项目内 `.agents/skills/`）。
- AI 使用路径：读取 skill → `fmn status --json` 获取进度 → 按需执行 `roster / keywords / format / files / map` → 展示 `fmn run --dry-run` 的行级差异 → 用户确认后 `fmn run --yes`。
- AI 可以调用用户已安装的内容识别插件来「按文件内容找学生」，把候选映射写回 `fmn map`，最终方案仍由用户确认。

### 3.5 与现有代码的复用

- 领域逻辑目前是 TypeScript（`matching`、`naming`、`renamePlan`、`keywordStrategy`、`naturalSort`、`workflowRules`）。
- 建议新建 Rust crate `formatname-core`，把这批纯函数移植过去，GUI 通过 Tauri 命令复用、CLI 直接链接；移植期间以现有 Vitest 用例作为**黄金测试向量**，保证两端行为一致。
- 状态契约继续以 `src/lib/types.ts` 为唯一事实来源，Rust 侧用 serde 结构镜像，字段变更同步更新。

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
