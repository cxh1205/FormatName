import { describe, expect, it } from 'vitest'
import {
  defaultShellFor,
  generateListCommands,
  generateRenameCommands,
  isShellKind,
  shellGroups,
  shellLabel,
  terminalGuide,
} from '../shell'
import type { RenamePlan } from '../types'

const plan: RenamePlan = {
  pairs: [
    { from: '张三 作业.docx', to: '张三_01.docx' },
    { from: "李四's.pdf", to: '李四_02.pdf' },
  ],
}

describe('shell 元信息', () => {
  it('按系统给出默认 shell', () => {
    expect(defaultShellFor('windows')).toBe('powershell')
    expect(defaultShellFor('macos')).toBe('macos-bash')
    expect(defaultShellFor('linux')).toBe('linux-bash')
  })

  it('Windows 同时提供 PowerShell / CMD / Git Bash 三种格式', () => {
    const windows = shellGroups().find((group) => group.label === 'Windows')
    expect(windows?.options.map((option) => option.kind)).toEqual(['powershell', 'cmd', 'git-bash'])
  })

  it('校验与标签', () => {
    expect(isShellKind('cmd')).toBe(true)
    expect(isShellKind('zsh')).toBe(false)
    expect(shellLabel('git-bash')).toBe('Git Bash')
  })
})

describe('generateRenameCommands', () => {
  it('PowerShell 用 Rename-Item 并转义单引号', () => {
    expect(generateRenameCommands(plan, 'powershell')).toBe(
      [
        "Rename-Item -LiteralPath '张三 作业.docx' -NewName '张三_01.docx'",
        "Rename-Item -LiteralPath '李四''s.pdf' -NewName '李四_02.pdf'",
      ].join('\n'),
    )
  })

  it('CMD 用 ren 并剔除双引号', () => {
    expect(generateRenameCommands({ pairs: [{ from: 'a"b.docx', to: 'c"d.docx' }] }, 'cmd')).toBe(
      'ren "ab.docx" "cd.docx"',
    )
  })

  it('POSIX 三种 bash 都生成 mv，并转义命令替换符号', () => {
    const tricky: RenamePlan = { pairs: [{ from: 'a$(rm -rf).docx', to: 'b`x`.docx' }] }
    const expected = 'mv -- "a\\$(rm -rf).docx" "b\\`x\\`.docx"'
    expect(generateRenameCommands(tricky, 'git-bash')).toBe(expected)
    expect(generateRenameCommands(tricky, 'macos-bash')).toBe(expected)
    expect(generateRenameCommands(tricky, 'linux-bash')).toBe(expected)
  })

  it('空计划返回空串', () => {
    expect(generateRenameCommands({ pairs: [] }, 'powershell')).toBe('')
  })
})

describe('generateListCommands', () => {
  it('按 shell 给出列出文件名的命令', () => {
    expect(generateListCommands('powershell')).toBe('Get-ChildItem -File -Name')
    expect(generateListCommands('cmd')).toBe('dir /b /a-d')
    expect(generateListCommands('git-bash')).toBe("ls -1p | grep -v '/$'")
    expect(generateListCommands('macos-bash')).toBe("ls -1p | grep -v '/$'")
    expect(generateListCommands('linux-bash')).toBe("ls -1p | grep -v '/$'")
  })

  it('clipboard 模式在打印的同时写入剪贴板', () => {
    expect(generateListCommands('powershell', { clipboard: true })).toBe(
      '$f = Get-ChildItem -File -Name; $f; $f | Set-Clipboard',
    )
    expect(generateListCommands('cmd', { clipboard: true })).toBe('dir /b /a-d & dir /b /a-d | clip')
    expect(generateListCommands('git-bash', { clipboard: true })).toBe(
      "ls -1p | grep -v '/$' | tee >(clip.exe)",
    )
    expect(generateListCommands('macos-bash', { clipboard: true })).toBe(
      "ls -1p | grep -v '/$' | tee >(pbcopy)",
    )
    expect(generateListCommands('linux-bash', { clipboard: true })).toBe(
      "ls -1p | grep -v '/$' | tee >(xclip -selection clipboard)",
    )
  })
})

describe('terminalGuide', () => {
  it('按系统给出打开终端的步骤', () => {
    const windows = terminalGuide('windows')
    expect(windows.title).toContain('Windows')
    expect(windows.steps.join(' ')).toContain('PowerShell')
    expect(windows.steps.join(' ')).toContain('Git Bash')

    expect(terminalGuide('macos').title).toContain('macOS')
    expect(terminalGuide('linux').title).toContain('Linux')
  })
})
