import type { FileEntry, OSType } from '@/types'

/** 根据 UA 自动检测系统 */
export function detectOS(): OSType {
  const ua = navigator.userAgent.toLowerCase()
  if (ua.includes('win')) return 'windows-ps'
  if (ua.includes('mac')) return 'macos'
  return 'linux'
}

/** 解析多行文件名 */
export function parseFileNames(rawText: string): FileEntry[] {
  const lines = rawText.split('\n').map(l => l.trim()).filter(l => l.length > 0)
  const seen = new Set<string>()
  return lines.filter(l => { if (seen.has(l)) return false; seen.add(l); return true }).map(line => {
    const i = line.lastIndexOf('.')
    if (i <= 0) return { originalName: line, name: line, extension: '', newName: null, status: 'ready' as const }
    return { originalName: line, name: line.substring(0, i), extension: line.substring(i), newName: null, status: 'ready' as const }
  })
}

export function validateFileEntries(entries: FileEntry[]): { valid: boolean; errors: string[] } {
  const errors: string[] = []
  if (entries.length === 0) errors.push('文件名为空，请至少输入一个文件名')
  return { valid: errors.length === 0, errors }
}

/* ================================================================
   OS 命令定义
   ================================================================ */

export interface OSInfo {
  key: OSType
  label: string
  /** 获取文件名的命令 */
  listCmd: string
  /** 获取文件名的操作步骤 */
  steps: string[]
}

export const OS_LIST: OSInfo[] = [
  {
    key: 'windows-ps',
    label: 'Windows PowerShell',
    listCmd: 'Get-ChildItem -File | Select-Object -ExpandProperty Name',
    steps: [
      '在文件资源管理器中打开目标文件夹',
      '在地址栏输入 powershell 后按回车',
      '复制以下命令到 PowerShell 中执行',
      '将输出结果粘贴到右侧输入框中',
    ],
  },
  {
    key: 'windows-cmd',
    label: 'Windows CMD',
    listCmd: 'dir /b',
    steps: [
      '在文件资源管理器中打开目标文件夹',
      '在地址栏输入 cmd 后按回车',
      '复制以下命令到 CMD 中执行',
      '将输出结果粘贴到右侧输入框中',
    ],
  },
  {
    key: 'macos',
    label: 'macOS 终端',
    listCmd: 'ls -1',
    steps: [
      '打开终端（Terminal.app）',
      '输入 cd 后将目标文件夹拖入终端，按回车',
      '复制以下命令到终端中执行',
      '将输出结果粘贴到右侧输入框中',
    ],
  },
  {
    key: 'linux',
    label: 'Linux 终端',
    listCmd: 'ls -1',
    steps: [
      '打开终端',
      '使用 cd 命令进入目标文件夹',
      '复制以下命令到终端中执行',
      '将输出结果粘贴到右侧输入框中',
    ],
  },
]

/* ================================================================
   重命名 / 回滚命令生成
   ================================================================ */

function escapeCmd(str: string) { return str }

function renameLine(oldFull: string, newFull: string, os: OSType): string {
  switch (os) {
    case 'windows-ps':  return `Rename-Item -Path "${oldFull}" -NewName "${newFull}"`
    case 'windows-cmd': return `ren "${oldFull}" "${newFull}"`
    case 'macos':
    case 'linux':       return `mv "${oldFull}" "${newFull}"`
  }
}

export function generateRenameCommands(entries: FileEntry[], osType: OSType): string {
  const lines = entries
    .filter(e => e.newName && e.status === 'ready')
    .map(e => renameLine(e.originalName, e.newName! + e.extension, osType))

  if (lines.length === 0) return '# 没有可重命名的文件'

  const c = osType.startsWith('windows') ? 'REM' : '#'
  return `${c} Format Name - 重命名脚本\n${c} 共 ${lines.length} 个文件\n\n` + lines.join('\n')
}

export function generateRollbackCommands(entries: FileEntry[], osType: OSType): string {
  const lines = entries
    .filter(e => e.newName && e.status === 'ready')
    .map(e => renameLine(e.newName! + e.extension, e.originalName, osType))

  if (lines.length === 0) return '# 没有需要回滚的文件'

  const c = osType.startsWith('windows') ? 'REM' : '#'
  return `${c} Format Name - 回滚脚本\n${c} 共 ${lines.length} 个文件\n\n` + lines.join('\n')
}
