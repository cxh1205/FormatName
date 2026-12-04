/**
 * 帮助文本。命令较多，拆成顶层概览与单命令两段。
 */

const TOP = `fmn —— FormatName 命令行工具（六步批量重命名）

用法：fmn <命令> [选项]

命令：
  status                      进度摘要 + 下一步建议 + 配置路径
  config [path|show]          配置文件路径 / 完整配置
  roster <file>               导入花名册（xlsx / csv / tsv）
  keywords [--list|--set]     关键词统计、内置建议与设置
  format [--list|--preset|--custom]  命名格式
  files [--folder|--paste-file]       文件清单
  map [--auto|--set|--custom]         新旧名映射
  run [--dry-run|--yes]               生成方案 / 执行
  e2e --roster <文件> --folder <目录>  一键跑完六步（默认 dry-run）
  help [命令]                  帮助
  skill show|install          输出 / 安装内置 skill
  uninstall                    自我卸载

全局选项：
  --json                      以 JSON 输出（供脚本与 AI 消费）
  --config <path>             指定配置文件路径
  -h, --help                  帮助

安全：run 默认 dry-run，只有 --yes 才真正改文件。
用「fmn help <命令>」查看单个命令的详细用法。`

const COMMAND_HELP: Record<string, string> = {
  status: `fmn status [--json]
查看当前进度、已有数据摘要、阻塞原因与下一步建议命令。`,
  config: `fmn config [path|show]
无参数或 path：输出配置文件绝对路径。
show：输出完整配置 JSON（包含六步状态）。`,
  roster: `fmn roster <file> [--no-header] [--json]
导入花名册。默认首行是表头，--no-header 表示首行是数据。
支持 .xlsx / .xls / .csv / .tsv。
无参数时查看当前花名册摘要。`,
  keywords: `fmn keywords [--list|--set a,b,c|--suggest] [--json]
无参数：当前选择与推荐。
--list：每列统计 + 内置推荐 + 被跳过的列。
--set：指定关键词与优先级（逗号分隔）。
--suggest：只输出推荐列名。`,
  format: `fmn format [--list|--preset <id>|--custom <模板>] [--json]
--list：预设与可用字段。
--preset：all / name_id / id_name / name / id。
--custom：模板，如 "{姓名}-{学号}"，{字段} 引用花名册列名。`,
  files: `fmn files [--folder <目录>|--paste-file <文件>] [--json]
--folder：列出目录下的文件（不递归、跳过隐藏文件与子目录）。
--paste-file：从一个纯文本文件读文件名列表（每行一个）。`,
  map: `fmn map [--auto|--set 文件=行号|--custom 文件=新名|--clear] [--json]
--auto：采用所有可信的自动匹配建议。
--set / --custom 可重复传入。行号从 0 起，与 JSON 输出一致。`,
  run: `fmn run [--dry-run|--yes] [--shell <shell>] [--json]
默认 dry-run：输出 from → to 差异与命令文本。
--yes：在 --folder 指定的目录里真正执行重命名，并写 rename-manifest.json。`,
  e2e: `fmn e2e --roster <文件> --folder <目录> [--format <模板>] [--dry-run|--yes] [--json]
从花名册与目录一键跑完六步：自动推荐关键词、排格式、自动匹配，最后生成方案（默认）或执行（--yes）。`,
  uninstall: `fmn uninstall [--dry-run|--yes]
删除配置文件（--yes 时），并提示如何删除可执行文件 / 包。`,
}

export function helpText(command?: string): string {
  if (!command || command === 'help') return TOP
  const detail = COMMAND_HELP[command]
  return detail ? `fmn ${command}\n\n${detail}` : `没有 ${command} 这个命令。\n\n${TOP}`
}
