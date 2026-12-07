/**
 * shell 命令生成一致性测试。
 *
 * 夹具：spec/conformance/shell-commands.json（20 个 case）。
 * 契约：spec/shell-commands.md（唯一权威）。
 *
 * 逐 case 比对命令文本，逐字节相等；不做 trim / 归一化 / 空白折叠，
 * 因此行尾有没有 LF、末尾有没有换行都能被测出来。
 * 断言处用 `// @case <id>` 标注，供 scripts/check-parity.mjs 收集 case 覆盖情况。
 *
 * 夹具 input 有三种形状：
 * - 重命名类 `{ shell, pairs }` → `generateRenameCommands(pairs, shell)`
 * - 列表类 `{ shell, clipboard }` → `generateListCommands(shell, clipboard)`
 * - 回退类 `{ shell, pairs }` → `generateRollbackCommands(pairs, shell)`（from/to 互换后生成）
 */

import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import {
  generateListCommands,
  generateRenameCommands,
  generateRollbackCommands,
  type ShellKind,
} from '../shell'
import type { RenamePair } from '../types'

/** 夹具里的一条 case。 */
interface ConformanceCase {
  id: string
  note?: string
  input: {
    shell: ShellKind
    /** 重命名类 / 回退类：改名对。 */
    pairs?: RenamePair[]
    /** 列表类：是否在打印的同时写入剪贴板。 */
    clipboard?: boolean
  }
  expected: { command: string }
}

/**
 * 取本文件的绝对 URL。
 *
 * 这里刻意把 `import.meta.url` 先存进变量：Vite 的 asset-import-meta-url 插件会把
 * `new URL('字面量', import.meta.url)` 改写成 http 资源地址，fileURLToPath 会因此报错；
 * 换成变量后仍然按「相对本文件」定位 spec/conformance 下的夹具。
 */
const moduleUrl = import.meta.url

const fixture = JSON.parse(
  readFileSync(
    fileURLToPath(
      new URL('../../../../spec/conformance/shell-commands.json', moduleUrl),
    ),
    'utf8',
  ),
) as { area: string; cases: ConformanceCase[] }

/** 本文件断言覆盖的 case id（与下面的 `it` 一一对应）。 */
const COVERED_CASE_IDS = [
  'shell-powershell-basic',
  'shell-powershell-quote',
  'shell-cmd-basic',
  'shell-cmd-quote',
  'shell-posix-basic',
  'shell-posix-escape',
  'shell-empty-plan',
  'shell-cjk-emoji',
  'shell-newline-join',
  'list-plain-powershell',
  'list-plain-cmd',
  'list-plain-git-bash',
  'list-plain-macos-bash',
  'list-plain-linux-bash',
  'list-clipboard-powershell',
  'list-clipboard-cmd',
  'list-clipboard-git-bash',
  'list-clipboard-macos-bash',
  'list-clipboard-linux-bash',
  'rollback-commands',
] as const

/** 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。 */
function loadCase(id: string): ConformanceCase {
  const found = fixture.cases.find((item) => item.id === id)
  if (!found) throw new Error(`夹具里没有 case：${id}`)
  return found
}

/** 取改名对；夹具里没有就是数据错误。 */
function pairsOf(testCase: ConformanceCase): RenamePair[] {
  if (!testCase.input.pairs) throw new Error(`夹具里缺少 pairs：${testCase.id}`)
  return testCase.input.pairs
}

/**
 * 与 spec/conformance/shell-commands.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case shell-powershell-basic
  'shell-powershell-basic',
  // @case shell-powershell-quote
  'shell-powershell-quote',
  // @case shell-cmd-basic
  'shell-cmd-basic',
  // @case shell-cmd-quote
  'shell-cmd-quote',
  // @case shell-posix-basic
  'shell-posix-basic',
  // @case shell-posix-escape
  'shell-posix-escape',
  // @case shell-empty-plan
  'shell-empty-plan',
  // @case shell-cjk-emoji
  'shell-cjk-emoji',
  // @case shell-newline-join
  'shell-newline-join',
  // @case list-plain-powershell
  'list-plain-powershell',
  // @case list-plain-cmd
  'list-plain-cmd',
  // @case list-plain-git-bash
  'list-plain-git-bash',
  // @case list-plain-macos-bash
  'list-plain-macos-bash',
  // @case list-plain-linux-bash
  'list-plain-linux-bash',
  // @case list-clipboard-powershell
  'list-clipboard-powershell',
  // @case list-clipboard-cmd
  'list-clipboard-cmd',
  // @case list-clipboard-git-bash
  'list-clipboard-git-bash',
  // @case list-clipboard-macos-bash
  'list-clipboard-macos-bash',
  // @case list-clipboard-linux-bash
  'list-clipboard-linux-bash',
  // @case rollback-commands
  'rollback-commands',
] as const
describe(`shell 命令生成一致性（${fixture.area}）`, () => {
  it('shell-powershell-basic：PowerShell 用 Rename-Item -LiteralPath，源名与目标名各自包在单引号里', () => {
    const testCase = loadCase('shell-powershell-basic')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-powershell-quote：PowerShell 单引号翻倍，$ 反引号 双引号 原样保留', () => {
    const testCase = loadCase('shell-powershell-quote')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-cmd-basic：CMD 用 ren，源名与目标名各自包在双引号里', () => {
    const testCase = loadCase('shell-cmd-basic')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-cmd-quote：CMD 剔除双引号，% & ^ 不转义', () => {
    const testCase = loadCase('shell-cmd-quote')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-posix-basic：POSIX 三种 bash 同为 mv --，源名与目标名各自包在双引号里', () => {
    const testCase = loadCase('shell-posix-basic')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-posix-escape：POSIX 对双引号、反斜杠、美元号、反引号各加一个反斜杠', () => {
    const testCase = loadCase('shell-posix-escape')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-empty-plan：空计划返回空串', () => {
    const testCase = loadCase('shell-empty-plan')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-cjk-emoji：中文与 emoji 原样透传，不做 Unicode 归一化', () => {
    const testCase = loadCase('shell-cjk-emoji')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('shell-newline-join：多条命令每条一行、用 LF 连接、末尾不追加换行', () => {
    const testCase = loadCase('shell-newline-join')
    expect(generateRenameCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-plain-powershell：PowerShell 只打印文件名', () => {
    const testCase = loadCase('list-plain-powershell')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-plain-cmd：CMD 只打印文件名', () => {
    const testCase = loadCase('list-plain-cmd')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-plain-git-bash：Git Bash 只打印文件名', () => {
    const testCase = loadCase('list-plain-git-bash')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-plain-macos-bash：macOS Bash 只打印文件名', () => {
    const testCase = loadCase('list-plain-macos-bash')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-plain-linux-bash：Linux Bash 只打印文件名', () => {
    const testCase = loadCase('list-plain-linux-bash')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-clipboard-powershell：PowerShell 打印的同时写入剪贴板', () => {
    const testCase = loadCase('list-clipboard-powershell')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-clipboard-cmd：CMD 打印的同时写入剪贴板', () => {
    const testCase = loadCase('list-clipboard-cmd')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-clipboard-git-bash：Git Bash 打印的同时写入剪贴板（clip.exe）', () => {
    const testCase = loadCase('list-clipboard-git-bash')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-clipboard-macos-bash：macOS Bash 打印的同时写入剪贴板（pbcopy）', () => {
    const testCase = loadCase('list-clipboard-macos-bash')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('list-clipboard-linux-bash：Linux Bash 打印的同时写入剪贴板（xclip -selection clipboard）', () => {
    const testCase = loadCase('list-clipboard-linux-bash')
    expect(generateListCommands(testCase.input.shell, testCase.input.clipboard === true)).toEqual(
      testCase.expected.command,
    )
  })

  it('rollback-commands：回退命令 = 把 from/to 互换后走同一个生成器', () => {
    const testCase = loadCase('rollback-commands')
    expect(generateRollbackCommands(pairsOf(testCase), testCase.input.shell)).toEqual(
      testCase.expected.command,
    )
  })

  it('夹具里的每个 case 都有对应断言', () => {
    expect([...fixture.cases.map((item) => item.id)].sort()).toEqual(
      [...COVERED_CASE_IDS].sort(),
    )
  })

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
