# fmn 完整命令与选项

命令面以 `spec/cli-commands.json` 为唯一来源；本文是它的使用说明。

## 全局选项

| 选项 | 说明 |
| :--- | :--- |
| `--json` | 以 JSON 输出（供脚本与 AI 消费） |
| `--quiet` | 只输出错误 |
| `--no-color` | 关闭颜色（非 TTY 时自动关闭） |
| `--lang zh-CN\|zh-TW\|en` | 输出语言，默认简体中文 |
| `--data-dir <dir>` | 指定数据目录（等价于旧的 `--config <path>`） |
| `--isolated` | 使用独立状态，不复用已安装桌面版的数据目录 |
| `--app-state` | 显式使用已安装桌面版的状态 |
| `--config <path>` | 兼容旧名，等价于 `--data-dir` |
| `-h, --help` | 帮助 |
| `-V, --version` | 版本（`fmn <版本>`） |

## 状态与诊断

### `fmn status`

进度摘要 + 下一步建议 + 状态来源。

- 输出：当前步骤与步骤名、阻塞码、能否前进、下一步命令、花名册摘要、关键词、格式、文件数、映射进度。
- 阻塞时 `data.blockReason` 给的是**码**（`NO_ROSTER` / `NO_KEYWORD` / `NO_FORMAT_FIELD` / `NO_FILES` / `UNMAPPED_FILES`），不是文案。
- `meta.stateSource` 取值：`app`（复用已安装桌面版）、`isolated`（独立状态）、`data-dir`（显式指定）。

### `fmn doctor`

自检：版本、数据目录、状态文件、锁、已安装桌面版探测、PATH、skill 是否可用。
每一项给「正常 / 异常 + 说明」；有异常时退出码为 1。

### `fmn app`

已安装的 FormatName 桌面版信息：路径、版本、数据目录、探测来源（registry / path / env）。

### `fmn config [path|show]`

- `path`（默认）：打印数据目录与状态文件路径。
- `show`：打印完整状态 JSON。

## 六步

### `fmn roster <文件>`

导入花名册。

| 选项 | 说明 |
| :--- | :--- |
| `--sheet <名称\|序号>` | 指定工作表（序号 1 起始） |
| `--delimiter <字符>` | 强制分隔符（csv / tsv 用） |
| `--no-header` | 首行不是表头 |

- 支持 `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv`；`.txt` 不支持（花名册必须是表格）。
- 导入后自动重置第 2–6 步的派生状态（关键词、格式、映射），文件列表保留。
- 找不到工作表 → 退出码 2。

### `fmn keywords [--list|--suggest|--explain] [--set <a,b>] [--policy k=v,...]`

| 选项 | 说明 |
| :--- | :--- |
| `--list` | 列出列统计与推荐（默认行为） |
| `--suggest` | 只输出推荐的列名，逗号分隔 |
| `--explain` | 逐列说明为什么推荐或跳过 |
| `--set <a,b>` | 设置参与匹配的列（顺序即优先级） |
| `--policy k=v,...` | 调整推荐阈值与开关 |

策略开关（`--policy`）：

| 键 | 默认 | 含义 |
| :--- | :--- | :--- |
| `shortNumericDigits` | 3 | 纯数字且不超过该位数的列不推荐 |
| `longTextLimit` | 24 | 最长取值超过该码点数的列不推荐 |
| `maxColumns` | 不限 | 推荐列数上限 |
| `includeDuplicateColumns` | false | 是否把有重复值的列也推荐 |
| `numbering` | priority | `priority`（号码 → 姓名 → 其余）或 `quality`（按列质量整体排序） |

### `fmn format [--list] [--preset <id>] [--custom "<模板>"]`

| 选项 | 说明 |
| :--- | :--- |
| `--list` | 列出预设 |
| `--preset <id>` | 使用预设：`all` / `name_id` / `id_name` / `name` / `id` |
| `--custom "<模板>"` | 自定义模板，`{列名}` 是字段，其余是分隔符 |

例：`fmn format --custom "{姓名}-{学号}"`。

### `fmn files (--folder <dir> | --paste-file <f> | --stdin)`

| 选项 | 说明 |
| :--- | :--- |
| `--folder <dir>` | 读取目录 |
| `--recursive` | 递归子目录 |
| `--include <glob>` | 只保留匹配的文件（可重复） |
| `--exclude <glob>` | 排除匹配的文件（可重复） |
| `--sort natural\|name\|mtime\|size` | 排序方式，默认 `natural` |
| `--paste-file <f>` | 从文件读文件名清单 |
| `--stdin` | 从标准输入读文件名清单 |

文件名按路径剥离（`/` 与 `\` 都算分隔符），重复名字只保留第一次。

### `fmn map [--auto [--strategy strict|balanced] | --set <file>=<row>... | --custom <file>=<name>... | --unmap <file>... | --clear | --list]`

| 选项 | 说明 |
| :--- | :--- |
| `--auto` | 自动把文件对应到花名册行 |
| `--strategy strict\|balanced` | 自动匹配的策略 |
| `--set <file>=<row>` | 手动指定行号（0 起始） |
| `--custom <file>=<name>` | 给文件指定自定义名字 |
| `--unmap <file>` | 取消某个文件的映射 |
| `--clear` | 清空全部映射 |
| `--list` | 列出当前映射 |

### `fmn plan [--on-conflict suffix|skip|fail] [--report <file>]`

生成重命名计划，**不改盘**。

- 输出：`pairs`（from → to）、`problems`（只给 `code` 与 `fileName`）、`duplicateCount`。
- 计划里有问题时退出码为 4。

### `fmn run [--dry-run] [--yes] [--on-conflict suffix|skip|fail] [--report <file>]`

执行重命名。

- **默认 dry-run**：只打印计划与终端命令，不改盘。
- `--yes` 才真正执行，并写 `rename-manifest-<时间戳>.json`。
- `--report <file>` 导出 JSON 报告。
- 部分文件失败时退出码为 5。

## 回退与校验

### `fmn undo [--manifest <path>] [--dry-run] [--yes]`

依据 manifest 反向改名；目标已存在时拒绝并报告，不覆盖。
不带 `--yes` 时只演练。

### `fmn verify`

校验当前状态与磁盘是否一致：映射的文件是否存在、目标名是否冲突、计划能否生成。

## AI 与集成

### `fmn skill (show|print|path|install|doctor)`

| 子命令 | 说明 |
| :--- | :--- |
| `show` | 输出内置 skill 原文 |
| `print` | 同上（供管道） |
| `path` | 打印将要安装到的路径，不写盘 |
| `install` | 安装 skill |
| `doctor` | 校验 frontmatter、引用文件、版本与已安装副本 |

`fmn skill install` 选项：`--agent claude|codex|generic`、`--dest <dir>`、`--project`、`--force`。
默认目标：`claude` → `~/.claude/skills/fmn/`，`codex` → `~/.codex/skills/fmn/`，
`generic` → `<项目>/.agents/skills/fmn/`；`--project` 装到当前项目下。

### `fmn completion <bash|zsh|fish|powershell>`

输出对应 shell 的补全脚本。

### `fmn uninstall [--dry-run] [--yes]`

移除 `fmn` 自己安装的文件与状态；默认演练，只删自己创建的，不删用户数据。

## 输出约定

- 人类可读输出沿用 `(n/6-步骤名)` 进度前缀。
- `--json` 输出信封：`{ ok, data | error { code, message, hint, details }, meta { version, stateSource, dataDir } }`。
- 退出码：`0` 成功、`1` 一般错误、`2` 用法错误、`3` 状态未就绪、`4` 计划含问题、
  `5` 执行部分失败、`6` 锁或权限、`7` 目标不存在、`8` 状态冲突。
