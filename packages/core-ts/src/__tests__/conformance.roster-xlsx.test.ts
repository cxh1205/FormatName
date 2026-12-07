/**
 * roster-xlsx 的一致性测试：读 spec/conformance/roster-xlsx.json 与二进制夹具，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_roster_xlsx.rs 读同一份夹具。
 */

import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { rosterFromWorkbook } from '../xlsx'
import type { RosterData } from '../types'

interface RosterXlsxCase {
  id: string
  note: string
  input: { fixture: string; hasHeader: boolean; sheet: string | number | null }
  expected: RosterData | null
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/roster-xlsx.json'), 'utf8'),
) as { area: string; cases: RosterXlsxCase[] }

/** 夹具文件可能是 .xlsx 或 .xls，按存在性挑选。 */
function fixtureBytes(name: string): ArrayBuffer {
  const base = join(process.cwd(), 'spec/fixtures/roster')
  for (const extension of ['.xlsx', '.xls']) {
    const path = join(base, `${name}${extension}`)
    if (existsSync(path)) {
      const buffer = readFileSync(path)
      return buffer.buffer.slice(
        buffer.byteOffset,
        buffer.byteOffset + buffer.byteLength,
      ) as ArrayBuffer
    }
  }
  throw new Error(`找不到花名册夹具：${name}`)
}

/**
 * 与 spec/conformance/roster-xlsx.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case xlsx-basic
  'xlsx-basic',
  // @case xlsx-leading-zero-text
  'xlsx-leading-zero-text',
  // @case xlsx-number-format-000
  'xlsx-number-format-000',
  // @case xlsx-float
  'xlsx-float',
  // @case xlsx-big-int
  'xlsx-big-int',
  // @case xlsx-date
  'xlsx-date',
  // @case xlsx-datetime
  'xlsx-datetime',
  // @case xlsx-date-1900-leap
  'xlsx-date-1900-leap',
  // @case xlsx-bool
  'xlsx-bool',
  // @case xlsx-error
  'xlsx-error',
  // @case xlsx-formula-cached
  'xlsx-formula-cached',
  // @case xlsx-empty-cells
  'xlsx-empty-cells',
  // @case xlsx-trailing-empty-columns
  'xlsx-trailing-empty-columns',
  // @case xlsx-merged-cells
  'xlsx-merged-cells',
  // @case xlsx-multi-sheet
  'xlsx-multi-sheet',
  // @case xlsx-sheet-select
  'xlsx-sheet-select',
  // @case xls-legacy
  'xls-legacy',
  // @case xlsx-header-only
  'xlsx-header-only',
  // @case xlsx-empty
  'xlsx-empty',
  // @case xlsx-sheet-index
  'xlsx-sheet-index',
] as const
describe('roster-xlsx', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, async () => {
      const actual = await rosterFromWorkbook(fixtureBytes(testCase.input.fixture), {
        hasHeader: testCase.input.hasHeader,
        sheet: testCase.input.sheet,
      })
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
