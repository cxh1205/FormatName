/**
 * shell 命令生成与终端引导。
 *
 * Web 端不能直接改文件，只能让用户复制命令。不同系统、不同终端对引号的处理
 * 完全不同，这里把五种 shell 分开定义：
 * - windows: PowerShell / CMD / Git Bash
 * - macos: macOS Bash
 * - linux: Linux Bash
 *
 * 界面只展示「当前系统默认 shell + 用户额外选择的 shell」，其余收进尾随菜单。
 *
 * 命令生成的规则以 `spec/shell-commands.md` 为唯一权威（逐字节的引用规则、LF 连接、
 * 末尾不追加换行、回退 = from/to 互换），对应夹具 `spec/conformance/shell-commands.json`。
 *
 * 说明：`terminalGuide` / `shellGroups` / shell 标签属于前端文案，按 spec §8 应移出 core；
 * 但迁移期 `src/` 与 `cli/` 仍在引用本文件的导出，暂留原位。
 */

import type { OSKind, RenamePair, RenamePlan } from './types'

export type ShellKind = 'powershell' | 'cmd' | 'git-bash' | 'macos-bash' | 'linux-bash'

export interface ShellOption {
  kind: ShellKind
  label: string
  os: OSKind
}

export const SHELL_OPTIONS: readonly ShellOption[] = [
  { kind: 'powershell', label: 'PowerShell', os: 'windows' },
  { kind: 'cmd', label: 'CMD', os: 'windows' },
  { kind: 'git-bash', label: 'Git Bash', os: 'windows' },
  { kind: 'macos-bash', label: 'macOS Bash', os: 'macos' },
  { kind: 'linux-bash', label: 'Linux Bash', os: 'linux' },
]

const DEFAULT_SHELL: Record<OSKind, ShellKind> = {
  windows: 'powershell',
  macos: 'macos-bash',
  linux: 'linux-bash',
}

export function isShellKind(value: unknown): value is ShellKind {
  return SHELL_OPTIONS.some((option) => option.kind === value)
}

/** 各系统的默认 shell。Windows 10/11 默认 PowerShell。 */
export function defaultShellFor(os: OSKind): ShellKind {
  return DEFAULT_SHELL[os]
}

export function shellOption(kind: ShellKind): ShellOption {
  return SHELL_OPTIONS.find((option) => option.kind === kind) ?? SHELL_OPTIONS[0]
}

export function shellLabel(kind: ShellKind): string {
  return shellOption(kind).label
}

export function shellOS(kind: ShellKind): OSKind {
  return shellOption(kind).os
}

export interface ShellGroup {
  label: string
  options: ShellOption[]
}

/** 菜单里的分组：Windows / macOS / Linux。 */
export function shellGroups(): ShellGroup[] {
  return [
    { label: 'Windows', options: SHELL_OPTIONS.filter((option) => option.os === 'windows') },
    { label: 'macOS', options: SHELL_OPTIONS.filter((option) => option.os === 'macos') },
    { label: 'Linux', options: SHELL_OPTIONS.filter((option) => option.os === 'linux') },
  ]
}

/**
 * PowerShell 单引号字符串（spec §4.1）：名字里的每一个单引号写成两个，
 * 其它字符一个字节都不改（`$` 反引号 `"` `\` 都按字面量处理）。
 *
 * 逐字符单趟处理，与 spec §9.1 的伪码一致。
 */
function quotePowerShell(value: string): string {
  let out = "'"
  for (const ch of value) {
    if (ch === "'") out += "''"
    else out += ch
  }
  return `${out}'`
}

/**
 * CMD 双引号字符串（spec §4.2）：文件名本身不允许双引号，这里兜底剔除。
 * 其余字符原样保留（`%` `!` `^` `&` `|` 等元字符不转义）。
 *
 * 逐字符单趟处理，与 spec §9.1 的伪码一致。
 */
function quoteCmd(value: string): string {
  let out = '"'
  for (const ch of value) {
    if (ch !== '"') out += ch
  }
  return `${out}"`
}

/**
 * POSIX 双引号（spec §4.3）：`"` `\` `$` 与反引号各前置一个反斜杠，其余字符原样保留。
 *
 * **单趟**处理：从左到右遍历一次，插入的反斜杠不再参与转义。
 * 不能用「先替换 `\` 再替换其它」的多次替换写法，否则新插入的反斜杠会被二次转义。
 */
function quotePosix(value: string): string {
  let out = '"'
  for (const ch of value) {
    if (ch === '"' || ch === '\\' || ch === '$' || ch === '`') out += '\\'
    out += ch
  }
  return `${out}"`
}

/** 未知 shell：按 spec §2 一律视为非法输入，不静默降级到某个默认 shell。 */
function unknownShell(shell: unknown): Error {
  return new Error(`UNKNOWN_SHELL: ${String(shell)}`)
}

/** 按 shell 生成一条重命名命令（spec §4）。 */
function renameCommandFor(from: string, to: string, shell: ShellKind): string {
  switch (shell) {
    case 'powershell':
      return `Rename-Item -LiteralPath ${quotePowerShell(from)} -NewName ${quotePowerShell(to)}`
    case 'cmd':
      return `ren ${quoteCmd(from)} ${quoteCmd(to)}`
    case 'git-bash':
    case 'macos-bash':
    case 'linux-bash':
      // 三种 POSIX shell 的重命名命令逐字节相同（`--` 用来终止选项解析）
      return `mv -- ${quotePosix(from)} ${quotePosix(to)}`
    default:
      throw unknownShell(shell)
  }
}

/**
 * 重命名命令的输入形态。
 *
 * spec §5 的签名是 `generateRenameCommands(pairs, shell)`；
 * 迁移期前端还在传带 `pairs` 字段的计划对象，两种都接受。
 */
export type RenameCommandInput =
  | readonly RenamePair[]
  | RenamePlan
  | { readonly pairs: readonly RenamePair[] }

/** 判断输入是不是「直接给 pairs 数组」的形态。 */
function isPairsArray(input: RenameCommandInput): input is readonly RenamePair[] {
  return Array.isArray(input)
}

/** 从输入里取改名对。 */
function toPairs(input: RenameCommandInput): readonly RenamePair[] {
  if (isPairsArray(input)) return input
  return input.pairs
}

/**
 * 生成重命名命令（spec §5）。
 *
 * - 空计划返回空串（长度 0）；
 * - 按输入顺序逐条生成，不排序、不去重；
 * - 条与条之间用一个 LF（U+000A）连接，末尾不追加换行，结果不含 CR。
 */
export function generateRenameCommands(input: RenameCommandInput, shell: ShellKind): string {
  const pairs = toPairs(input)
  if (pairs.length === 0) return ''
  return pairs.map((pair) => renameCommandFor(pair.from, pair.to, shell)).join('\n')
}

/**
 * 生成回退命令（spec §7）。
 *
 * 不另写一套生成器：把计划的 `from` / `to` 逐条互换后，交给同一个 `generateRenameCommands`。
 * 顺序不变，被转义的是互换后的 `from` / `to`。
 */
export function generateRollbackCommands(pairs: readonly RenamePair[], shell: ShellKind): string {
  return generateRenameCommands(
    pairs.map((pair) => ({ from: pair.to, to: pair.from })),
    shell,
  )
}

export interface ListCommandOptions {
  /** 是否让命令在打印的同时把结果写入剪贴板（第 4 步的「复制后粘贴」流程）。 */
  clipboard?: boolean
}

/** 单纯的列文件名命令（spec §6.1，逐字固定）。 */
function plainListCommand(shell: ShellKind): string {
  switch (shell) {
    case 'powershell':
      return 'Get-ChildItem -File -Name'
    case 'cmd':
      return 'dir /b /a-d'
    case 'git-bash':
    case 'macos-bash':
    case 'linux-bash':
      // -p 给目录加 /，再过滤掉目录行，只留文件名
      return "ls -1p | grep -v '/$'"
    default:
      throw unknownShell(shell)
  }
}

/** 打印的同时写入剪贴板的列文件名命令（spec §6.2，逐字固定）。 */
function clipboardListCommand(shell: ShellKind): string {
  switch (shell) {
    case 'powershell':
      // 先给变量赋值、再打印、最后写剪贴板
      return '$f = Get-ChildItem -File -Name; $f; $f | Set-Clipboard'
    case 'cmd':
      // 第一条负责打印，第二条负责复制
      return 'dir /b /a-d & dir /b /a-d | clip'
    case 'git-bash':
      // tee 同时写 stdout 和进程替换里的 clip.exe
      return "ls -1p | grep -v '/$' | tee >(clip.exe)"
    case 'macos-bash':
      return "ls -1p | grep -v '/$' | tee >(pbcopy)"
    case 'linux-bash':
      // Linux 需要 xclip 或 wl-copy；装哪个都行
      return "ls -1p | grep -v '/$' | tee >(xclip -selection clipboard)"
    default:
      throw unknownShell(shell)
  }
}

/**
 * 生成「列出当前文件夹所有文件名」的命令（spec §6）。
 *
 * 默认只打印；`clipboard` 为 true 时在打印的同时写入系统剪贴板，
 * 用户回到第 4 步直接 Ctrl / Cmd + V 即可，不需要手动选中复制。
 *
 * 结果只有一行，不含 LF，末尾不追加换行。
 * 第二个参数既接受布尔值（spec 签名），也接受迁移期前端在用的 `{ clipboard }` 对象。
 */
export function generateListCommands(
  shell: ShellKind,
  clipboard: boolean | ListCommandOptions = {},
): string {
  const wantClipboard = typeof clipboard === 'boolean' ? clipboard : clipboard.clipboard === true
  if (!wantClipboard) return plainListCommand(shell)
  return clipboardListCommand(shell)
}

export interface TerminalGuide {
  title: string
  steps: string[]
  note?: string
}

/** 按系统给出「在作业文件夹里打开终端」的步骤。 */
export function terminalGuide(os: OSKind): TerminalGuide {
  if (os === 'windows') {
    return {
      title: '在 Windows 中打开终端',
      steps: [
        '在资源管理器里打开作业文件夹。',
        '点一下地址栏，输入 powershell 或 cmd 后按回车；终端会直接定位到该文件夹。',
        '也可以按住 Shift 右键空白处，选择「在此处打开 PowerShell 窗口」（或「在此处打开命令窗口」）。',
        'Git Bash 用户：右键空白处 → 「Git Bash Here」。',
      ],
      note: '路径里有中文或空格时，先确认终端标题栏显示的目录就是作业文件夹。',
    }
  }
  if (os === 'macos') {
    return {
      title: '在 macOS 中打开终端',
      steps: [
        '在访达里打开作业文件夹。',
        '右键文件夹 → 服务 → 「新建位于文件夹位置的终端窗口」。',
        '或者打开「终端」，输入 cd 加一个空格，把文件夹拖进窗口后回车。',
      ],
      note: '不确定路径时，可以在终端里输入 pwd 确认当前目录。',
    }
  }
  return {
    title: '在 Linux 中打开终端',
    steps: [
      '在文件管理器里打开作业文件夹。',
      '右键空白处 → 「在终端中打开」。',
      '或者打开终端，输入 cd 后把文件夹拖进窗口再回车。',
    ],
    note: '不同桌面环境的右键菜单名称略有差异，找「Open in Terminal」即可。',
  }
}
