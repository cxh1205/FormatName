/**
 * 极简命令行参数解析。
 *
 * 不引入 commander / yargs：fmn 的命令数量有限，手写一个约 60 行的解析器，
 * 支持 `--flag`、`--flag value`、`--flag=value`、可重复的 `--set a=1 --set b=2`。
 */

import type { ParsedArgs } from './types'

/** 需要带值的选项名；未列出的选项一律当作布尔。 */
const VALUE_OPTIONS = new Set([
  'config',
  'folder',
  'set',
  'custom',
  'preset',
  'template',
  'paste-file',
  'shell',
  'dest',
  'scope',
  'roster',
  'format',
])

/** 可以重复出现的选项，值收集成数组。 */
const REPEATABLE_OPTIONS = new Set(['set', 'custom'])

function readValue(args: string[], index: number): { value: string; next: number } {
  const token = args[index]
  const equals = token.indexOf('=')
  if (equals >= 0) {
    return { value: token.slice(equals + 1), next: index + 1 }
  }
  const next = args[index + 1]
  if (next !== undefined && !next.startsWith('-')) {
    return { value: next, next: index + 2 }
  }
  return { value: 'true', next: index + 1 }
}

export function parseArgs(argv: readonly string[]): ParsedArgs {
  const args = [...argv]
  const flags = new Map<string, string | boolean | string[]>()
  const positionals: string[] = []
  let command = ''
  let help = false

  for (let index = 0; index < args.length; index += 1) {
    const token = args[index]
    if (token === '--help' || token === '-h') {
      help = true
      continue
    }
    if (token.startsWith('--')) {
      const name = token.slice(2)
      const flag = name.includes('=') ? name.slice(0, name.indexOf('=')) : name
      if (VALUE_OPTIONS.has(flag) || token.includes('=')) {
        const { value, next } = readValue(args, index)
        if (REPEATABLE_OPTIONS.has(flag)) {
          const existing = flags.get(flag)
          const list = Array.isArray(existing) ? existing : []
          flags.set(flag, [...list, value])
        } else {
          flags.set(flag, value)
        }
        index = next - 1
      } else {
        flags.set(flag, true)
      }
      continue
    }
    if (token.startsWith('-') && token.length > 1 && token !== '-') {
      // 短选项只支持 -h；其余忽略，避免误吞文件名里的连字符。
      if (token === '-h') help = true
      continue
    }
    if (command === '') command = token
    else positionals.push(token)
  }

  return { command, positionals, flags, help }
}

/** 从解析结果里取一个字符串选项。 */
export function strFlag(args: ParsedArgs, name: string): string | undefined {
  const value = args.flags.get(name)
  return typeof value === 'string' ? value : undefined
}

/** 取重复选项的字符串数组。 */
export function listFlag(args: ParsedArgs, name: string): string[] {
  const value = args.flags.get(name)
  if (Array.isArray(value)) return value
  return typeof value === 'string' && value !== 'true' ? [value] : []
}

/** 取选项的第一个字符串值（兼容可重复选项）。 */
export function firstFlag(args: ParsedArgs, name: string): string | undefined {
  const value = args.flags.get(name)
  if (typeof value === 'string' && value !== 'true') return value
  if (Array.isArray(value)) return value[0]
  return undefined
}

/** 布尔选项。 */
export function boolFlag(args: ParsedArgs, name: string): boolean {
  const value = args.flags.get(name)
  return value === true || value === 'true'
}
