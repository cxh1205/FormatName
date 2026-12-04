/**
 * 内置 skill 原文。
 *
 * `fmn skill show` 直接输出；`fmn skill install` 复制成 SKILL.md，供 agent 阅读。
 * 仓库里另有 skills/fmn/SKILL.md 作为人类可读版本，内容与此保持一致。
 */

import fs from 'node:fs'
import path from 'node:path'

export const SKILL_MD = `# fmn —— FormatName 命令行工具

fmn 是 FormatName 的六步批量重命名 CLI，与 GUI 共用同一套匹配 / 命名 / 状态契约。
安装：把 release 里对应平台的单个可执行文件（fmn.exe 或 fmn）放进 PATH 即可，不需要 Node。
安全第一：默认只生成方案（dry-run），改文件必须显式 --yes。

## 命令速查

\`\`\`
fmn status [--json]                     # 进度摘要 + 下一步建议 + 配置路径
fmn config [path]                       # 输出配置文件路径（默认）
fmn config show                         # 输出完整配置 JSON
fmn roster <file> [--no-header]         # 导入花名册（xlsx / csv / tsv）
fmn roster                              # 查看当前花名册摘要
fmn keywords --list [--json]            # 列统计 + 内置推荐（供 AI 选择）
fmn keywords --set 姓名,学号            # 指定关键词与优先级
fmn format --list                       # 预设格式 + 可用字段
fmn format --preset name_id             # 预设：all / name_id / id_name / name / id
fmn format --custom "{姓名}-{学号}"      # 自定义模板
fmn files --folder <目录>                # 列出目录下的文件
fmn files --paste-file <列表.txt>        # 从文件读文件名列表
fmn map --auto [--json]                 # 自动匹配，采纳可信建议
fmn map --set 文件.docx=3                # 手动映射：文件 = 花名册行号（0 起）
fmn map --custom 文件.docx=新名字.docx   # 自定义名称
fmn run [--dry-run] [--json]            # 生成命名方案（默认）
fmn run --yes                           # 真正执行重命名
fmn e2e --roster <文件> --folder <目录>   # 一键跑完六步（默认 dry-run，--yes 执行）
fmn help [命令]
fmn skill show                          # 输出本 skill
fmn skill install [--dest <目录>]
fmn uninstall [--dry-run] [--yes]
\`\`\`

## AI 使用流程

1. \`fmn status --json\` 读取进度与已有数据。
2. 按 step 执行对应命令：roster → keywords → format → files → map。
3. \`fmn run --dry-run --json\` 生成行级差异，交给用户确认。
4. 用户确认后 \`fmn run --yes\`。

## 状态文件

- 默认在用户目录：Windows \`%APPDATA%\\fmn\\fmn.config.json\`，macOS/Linux \`~/.config/fmn/fmn.config.json\`。
- 用 \`--config <path>\` 或环境变量 \`FNM_CONFIG\` 指向别处；\`fmn config\` 查看实际路径。
- 状态结构复用 GUI 的 WorkflowState，字段一致。

## 安全约束

- \`run\` 默认 dry-run；只有 \`--yes\` 才改文件。
- 重命名走两阶段（先临时名再目标名），并写 rename-manifest.json 便于回查。
- 不读取文件内容，不做网络请求；匹配只基于文件名。
`;

export function installSkill(dest: string): string {
  const target = path.join(path.resolve(dest), 'SKILL.md')
  fs.mkdirSync(path.dirname(target), { recursive: true })
  fs.writeFileSync(target, SKILL_MD, 'utf8')
  return target
}
