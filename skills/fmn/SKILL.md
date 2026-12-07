---
name: fmn
description: Use when batch-renaming files from a roster with the fmn CLI (FormatName): importing rosters, choosing keyword columns, building filename formats, listing files, mapping files to students, dry-running, executing, undoing, and inspecting state shared with the desktop app. Use it whenever a user wants many files renamed to match a spreadsheet, or when an agent needs a scriptable, reversible rename workflow.
license: MIT
metadata:
  version: 3.1.1
  homepage: https://github.com/cxh1205/FormatName
---

# fmn —— 按花名册批量重命名

`fmn` 是 FormatName 的命令行工具，与桌面端**共用同一套规则和同一个状态文件**：
桌面端做的每一步，`fmn` 都能接着做；`fmn` 改过的状态，桌面端重新聚焦窗口就能看到。

本文件面向 AI 助手与自动化脚本。完整命令与选项见 [references/commands.md](references/commands.md)，
状态结构与共享配置见 [references/state-and-config.md](references/state-and-config.md)，
报错与退出码见 [references/troubleshooting.md](references/troubleshooting.md)。

## 何时使用

- 用户要按花名册（Excel / CSV）批量重命名一批文件；
- 需要先看计划、再决定是否执行的场景（`fmn plan` 永远不改盘）；
- 需要撤销上一次重命名；
- 桌面端与命令行交替处理同一批作业。

**不要用于**：按文件内容检索、只改扩展名、按目录结构批量整理——这些不在 `fmn` 的能力范围内。

## 前置条件

1. 安装 `fmn` 并放进 PATH（Windows 解压后把目录加进 PATH，macOS / Linux 建议放到 `/usr/local/bin`）。
2. 自检：

   ```bash
   fmn doctor
   ```

   `doctor` 会检查版本、数据目录、状态文件、锁、已安装的桌面版、PATH 与 skill；有异常先按提示处理。

3. 如果机器上装了 FormatName 桌面版，`fmn` 会**自动复用它的数据目录与状态**。
   想用独立状态（例如并行跑另一批作业）就加 `--isolated`；想指定目录用 `--data-dir <dir>`。

## 快速开始（六步）

`fmn` 的工作流和桌面端一致，分六步，状态可以随时中断、下次接着走。

```bash
fmn status                      # 1. 看当前进度与下一步建议
fmn roster 花名册.csv            # 2. 导入花名册（xlsx / xls / csv / tsv）
fmn keywords --list             # 3. 看列统计与推荐关键词
fmn keywords --set 姓名,学号     #    确认参与匹配的列（顺序即优先级）
fmn format --preset name_id     # 4. 设定命名格式
fmn files --folder ./作业        # 5. 列出待重命名的文件
fmn map --auto                  # 6. 自动把文件对应到花名册行
fmn plan                        #    生成计划（不改盘）
fmn run --dry-run               #    再演练一次（打印终端命令）
fmn run --yes                   #    真正执行（写 manifest，可撤销）
```

## AI 作业流程（推荐顺序）

1. `fmn status --json` 读当前进度；`meta.stateSource` 说明状态来自哪（`app` / `isolated` / `data-dir`）。
2. 按 `status` 给的下一步命令逐步执行；每步之后可以再 `fmn status` 确认。
3. 到第 5 步（映射）时**必须让用户确认映射结果**，不要自作主张直接执行。
4. `fmn plan --json` 看清楚 `pairs` 与 `problems`；`problems` 非空时先解决，不要直接 `run`。
5. 用户确认后 `fmn run --yes`。
6. `fmn verify` 复核；用户不满意就 `fmn undo --yes`。

解析式调用建议统一加 `--json`，输出是稳定的信封：

```json
{ "ok": true, "data": { }, "meta": { "version": "3.1.1", "stateSource": "app", "dataDir": "…" } }
```

失败时：

```json
{ "ok": false, "error": { "code": "BLOCKED", "message": "…", "hint": "…" }, "meta": { } }
```

## 常用命令速查

| 目的 | 命令 |
| :--- | :--- |
| 看进度与下一步 | `fmn status` |
| 自检环境 | `fmn doctor` |
| 看已安装的桌面版 | `fmn app` |
| 数据目录与状态文件路径 | `fmn config path` |
| 完整状态 JSON | `fmn config show` |
| 导入花名册 | `fmn roster <文件>` |
| 看列统计与推荐 | `fmn keywords --list` |
| 设定关键词 | `fmn keywords --set 姓名,学号` |
| 调整推荐阈值 | `fmn keywords --policy longTextLimit=32` |
| 看 / 设命名格式 | `fmn format --list` / `fmn format --custom "{姓名}-{学号}"` |
| 列出文件 | `fmn files --folder ./作业 --recursive` |
| 自动映射 | `fmn map --auto` |
| 看计划 | `fmn plan` |
| 演练 / 执行 | `fmn run --dry-run` / `fmn run --yes` |
| 撤销 | `fmn undo --yes` |
| 校验 | `fmn verify` |
| 安装 skill | `fmn skill install --agent claude` |

## 安全约束（必须遵守）

- **默认不改盘**：`plan`、`run`（不带 `--yes`）、`undo`（不带 `--yes`）、`uninstall`（不带 `--yes`）都是演练。
- 只有显式 `--yes` 才会写盘；`run --yes` 会写 `rename-manifest-<时间戳>.json`，可用 `fmn undo --yes` 撤销。
- 不读文件内容，只按文件名与花名册匹配；不联网。
- 重命名走两阶段（先改临时名再改目标名），避免两个文件互换时撞名。
- 冲突默认自动加 `(1)`、`(2)` 编号；`--on-conflict skip` 跳过冲突文件，`--on-conflict fail` 整批中止。
- 不删除用户文件。

## 排错

先看退出码：`0` 成功、`1` 一般错误、`2` 用法错误、`3` 状态未就绪、`4` 计划含问题、
`5` 执行部分失败、`6` 锁或权限、`7` 目标不存在、`8` 状态冲突。
详细对照见 [references/troubleshooting.md](references/troubleshooting.md)。

## 安装 skill

```bash
fmn skill install --agent claude   # 装到 ~/.claude/skills/fmn
fmn skill install --agent codex     # 装到 ~/.codex/skills/fmn
fmn skill install --agent generic   # 装到 <项目>/.agents/skills/fmn
fmn skill path                      # 只看路径，不写盘
fmn skill doctor                    # 校验已安装副本
```

`references/` 目录里的文档中英皆可；正文以中文为准，命令与选项以 [references/commands.md](references/commands.md) 为准。
