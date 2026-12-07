/**
 * 两端一致性检查。
 *
 * spec/conformance/*.json 是唯一夹具来源：
 * - TypeScript 侧：packages/core-ts/src/__tests__/conformance.*.test.ts，断言处标注 `// @case <id>`
 * - Rust 侧：crates/core/tests/conformance_*.rs，断言处标注 `#[case("<id>")]` 或 `// @case <id>`
 *
 * 检查：
 * 1. 每个 area 的全部 case id 都被 TS 侧断言；
 * 2. 每个 area 的全部 case id 都被 Rust 侧断言；
 * 3. 测试里出现的 id 必须存在于某个 area（防拼写漂移）；
 * 4. 每个 area 至少各有一个 TS 与 Rust 测试文件。
 *
 * 用法：node scripts/check-parity.mjs [--warn] [--json]
 */

import { existsSync } from 'node:fs'
import { join, relative } from 'node:path'
import { finish, hasFlag, readJson, readText, walkFiles } from './lib/common.mjs'

const argv = process.argv.slice(2)
const root = process.cwd()
const problems = []
const notes = []

const conformanceDir = join(root, 'spec', 'conformance')
if (!existsSync(conformanceDir)) {
  finish('check-parity', ['spec/conformance 不存在'], { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
}

/** area -> id[] */
const areas = new Map()
for (const file of walkFiles(conformanceDir, { extensions: ['.json'] })) {
  const data = readJson(file)
  if (!data || typeof data !== 'object') {
    problems.push(`${relative(root, file)} 不是合法 JSON`)
    continue
  }
  const area = data.area || relative(conformanceDir, file).replace(/\\/g, '/').replace(/\.json$/, '')
  const ids = (data.cases || []).map((item) => item.id)
  if (ids.some((id) => typeof id !== 'string' || id === '')) {
    problems.push(`${area} 存在缺失 id 的 case`)
  }
  if (new Set(ids).size !== ids.length) problems.push(`${area} 存在重复的 case id`)
  areas.set(area, ids)
}

const allIds = new Set()
for (const ids of areas.values()) for (const id of ids) allIds.add(id)

/** 收集某一侧测试文件里出现的 case id。 */
function collect(ids, dir, pattern) {
  const found = new Set()
  if (!existsSync(dir)) return { found, files: [] }
  const files = walkFiles(dir, { extensions: ['.ts', '.rs'] }).filter((file) => pattern.test(relative(dir, file).replace(/\\/g, '/')))
  for (const file of files) {
    const text = readText(file) || ''
    const patterns = [
      /\/\/\s*@case\s+([A-Za-z0-9._-]+)/g,
      /#\[case\(\s*"([^"]+)"\s*\)\]/g,
    ]
    for (const regex of patterns) {
      let match
      while ((match = regex.exec(text)) !== null) found.add(match[1])
    }
  }
  return { found, files }
}

const ts = collect(new Set(), join(root, 'packages', 'core-ts', 'src', '__tests__'), /^conformance\..+\.test\.ts$/)
const rs = collect(new Set(), join(root, 'crates', 'core', 'tests'), /^conformance_.+\.rs$/)

notes.push(`TypeScript 一致性测试：${ts.files.length} 个文件，覆盖 ${ts.found.size} 个 case`)
notes.push(`Rust 一致性测试：${rs.files.length} 个文件，覆盖 ${rs.found.size} 个 case`)

for (const [area, ids] of areas) {
  const missingTs = ids.filter((id) => !ts.found.has(id))
  const missingRs = ids.filter((id) => !rs.found.has(id))
  if (missingTs.length > 0) problems.push(`${area}: TypeScript 侧缺少 case：${missingTs.join(', ')}`)
  if (missingRs.length > 0) problems.push(`${area}: Rust 侧缺少 case：${missingRs.join(', ')}`)
  if (missingTs.length === 0 && missingRs.length === 0) {
    notes.push(`${area}: ${ids.length} 个 case 两端齐备`)
  }
}

for (const id of ts.found) {
  if (!allIds.has(id)) problems.push(`TypeScript 侧的 case id「${id}」在 spec/conformance 里不存在`)
}
for (const id of rs.found) {
  if (!allIds.has(id)) problems.push(`Rust 侧的 case id「${id}」在 spec/conformance 里不存在`)
}

if (areas.size > 0) {
  if (ts.files.length === 0) problems.push('找不到 packages/core-ts/src/__tests__/conformance.*.test.ts')
  if (rs.files.length === 0) problems.push('找不到 crates/core/tests/conformance_*.rs')
}

for (const note of notes) console.log(`  - ${note}`)
finish('check-parity', problems, { warn: hasFlag(argv, '--warn'), json: hasFlag(argv, '--json') })
