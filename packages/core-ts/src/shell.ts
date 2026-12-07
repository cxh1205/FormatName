/**
 * 命令生成与终端引导。
 *
 * Web 端不能直接改文件，只能让用户复制命令。不同系统、不同终端对引号的处理
 * 完全不同，这里把五种 shell 分开定义：
 * - windows: PowerShell / CMD / Git Bash
 * - macos: macOS Bash
 * - linux: Linux Bash
 *
 * 界面只展示「当前系统默认 shell + 用户额外选择的 shell」，其余收进尾随菜单。
 */

import type { OSKind } from './platform'
import type { RenamePlan } from './types'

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

/** PowerShell 单引号字符串：内部的单引号写成两个。 */
function quotePowerShell(value: string): string {
  return `'${value.replace(/'/g, "''")}'`
}

/** CMD 双引号字符串：文件名本身不允许双引号，这里兜底剔除。 */
function quoteCmd(value: string): string {
  return `"${value.replace(/"/g, '')}"`
}

/** POSIX 双引号：转义 \ " $ 与反引号，避免命令替换。 */
function quotePosix(value: string): string {
  return `"${value.replace(/(["\\$`])/g, '\\$1')}"`
}

/** 按 shell 生成一条重命名命令。 */
function renameCommandFor(from: string, to: string, shell: ShellKind): string {
  switch (shell) {
    case 'powershell':
      return `Rename-Item -LiteralPath ${quotePowerShell(from)} -NewName ${quotePowerShell(to)}`
    case 'cmd':
      return `ren ${quoteCmd(from)} ${quoteCmd(to)}`
    default:
      return `mv -- ${quotePosix(from)} ${quotePosix(to)}`
  }
}

/**
 * 生成重命名命令。
 * 空计划返回空串；每条一行，整段可直接粘进终端。
 */
export function generateRenameCommands(plan: RenamePlan, shell: ShellKind): string {
  if (plan.pairs.length === 0) return ''
  return plan.pairs.map((pair) => renameCommandFor(pair.from, pair.to, shell)).join('\n')
}

export interface ListCommandOptions {
  /** 是否让命令在打印的同时把结果写入剪贴板（第 4 步的「复制后粘贴」流程）。 */
  clipboard?: boolean
}

/** 单纯的列文件名命令。 */
function plainListCommand(shell: ShellKind): string {
  switch (shell) {
    case 'powershell':
      return 'Get-ChildItem -File -Name'
    case 'cmd':
      return 'dir /b /a-d'
    default:
      // -p 给目录加 /，再过滤掉目录行，只留文件名
      return "ls -1p | grep -v '/$'"
  }
}

/**
 * 生成「列出当前文件夹所有文件名」的命令。
 *
 * 默认只打印；传 `clipboard: true` 时在打印的同时写入系统剪贴板，
 * 用户回到第 4 步直接 Ctrl / Cmd + V 即可，不需要手动选中复制。
 */
export function generateListCommands(shell: ShellKind, options: ListCommandOptions = {}): string {
  const plain = plainListCommand(shell)
  if (!options.clipboard) return plain

  switch (shell) {
    case 'powershell':
      // 先打印变量内容，再把同一份内容写进剪贴板
      return '$f = Get-ChildItem -File -Name; $f; $f | Set-Clipboard'
    case 'cmd':
      // 第一条负责打印，第二条负责复制
      return 'dir /b /a-d & dir /b /a-d | clip'
    case 'git-bash':
      // tee 同时写 stdout 和进程替换里的 clip.exe
      return `${plain} | tee >(clip.exe)`
    case 'macos-bash':
      return `${plain} | tee >(pbcopy)`
    default:
      // Linux 需要 xclip 或 wl-copy；装哪个都行
      return `${plain} | tee >(xclip -selection clipboard)`
  }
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
