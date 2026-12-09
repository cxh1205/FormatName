/**
 * fmn 体积预算检查：单文件 ≤ 8 MB。
 *
 * 用法：node scripts/check-size.mjs [--bin <path>] [--limit <MB>] [--warn] [--json]
 * 环境变量：FMN_BIN（指定二进制路径）
 */

import { existsSync, statSync } from 'node:fs'
import { join } from 'node:path'
import { finish, flagValue, hasFlag } from './lib/common.mjs'

const argv = process.argv.slice(2)
const root = process.cwd()
const problems = []
const notes = []

const limitMb = Number(flagValue(argv, '--limit') || process.env.FMN_SIZE_LIMIT_MB || 8)
const limitBytes = limitMb * 1024 * 1024

/**
 * 候选路径列表。
 *
 * 每个候选都补一个 `.exe` 变体：Git Bash 的 `[ -f fmn ]` 会自动命中 `fmn.exe`，
 * 而 Node 的 `existsSync` 不会——两者不一致会让「先判断再传参」的写法在
 * Windows runner 上找不到二进制。统一在脚本里补后缀，两端行为就一致了。
 */
function expandCandidates(values) {
  const out = []
  for (const value of values.filter(Boolean)) {
    out.push(value)
    if (!value.endsWith('.exe')) out.push(`${value}.exe`)
  }
  return out
}

const candidates = expandCandidates([
  flagValue(argv, '--bin'),
  process.env.FMN_BIN,
  join(root, 'target', 'release', 'fmn'),
  join(root, 'crates', 'cli', 'target', 'release', 'fmn'),
])

const binary = candidates.find((candidate) => existsSync(candidate))
if (!binary) {
  const message = `找不到 fmn 二进制（已尝试：${candidates.join('、')}）`
  if (hasFlag(argv, '--warn')) {
    console.log(`[check-size] ${message}（--warn 跳过）`)
    process.exit(0)
  }
  console.log(`[check-size] ${message}`)
  process.exit(1)
}

const size = statSync(binary).size
const mb = size / 1024 / 1024
notes.push(`二进制：${binary}`)
notes.push(`体积：${(size / 1024).toFixed(1)} KB（${mb.toFixed(2)} MB）`)
notes.push(`预算：${limitMb} MB`)

if (size > limitBytes) {
  problems.push(`fmn 体积 ${mb.toFixed(2)} MB 超过预算 ${limitMb} MB`)
}

for (const note of notes) console.log(`  - ${note}`)
finish('check-size', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
