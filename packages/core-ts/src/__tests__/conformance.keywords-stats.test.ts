/**
 * keywords-stats 的一致性测试：读 spec/conformance/keywords-stats.json，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_keywords_stats.rs 读同一份夹具。
 */

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { columnStats } from '../keywords'
import type { RosterData } from '../types'

interface KeywordsStatsCase {
  id: string
  note: string
  input: { headers: string[]; rows: string[][] }
  expected: Array<{
    index: number
    header: string
    nonEmpty: number
    unique: number
    duplicateGroups: number
    nonEmptyRate: number
    allNumeric: boolean
    maxDigits: number
    maxLength: number
  }>
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/keywords-stats.json'), 'utf8'),
) as { area: string; cases: KeywordsStatsCase[] }

/**
 * 与 spec/conformance/keywords-stats.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case stats-basic
  'stats-basic',
  // @case stats-empty-column
  'stats-empty-column',
  // @case stats-numeric
  'stats-numeric',
  // @case stats-mixed-numeric
  'stats-mixed-numeric',
  // @case stats-maxlength-codepoints
  'stats-maxlength-codepoints',
  // @case stats-whitespace-only
  'stats-whitespace-only',
] as const
describe('keywords-stats', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const roster: RosterData = {
        headers: testCase.input.headers,
        rows: testCase.input.rows,
        source: 'csv',
      }
      const actual = columnStats(roster)
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
