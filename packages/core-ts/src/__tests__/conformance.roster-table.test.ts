/**
 * roster-table 的一致性测试：读 spec/conformance/roster-table.json，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_roster_table.rs 读同一份夹具。
 */

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { tableToRoster } from '../roster'
import type { RosterData, RosterSource } from '../types'

interface RosterTableCase {
  id: string
  note: string
  input: { matrix: string[][]; hasHeader: boolean; source: RosterSource }
  expected: RosterData | null
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/roster-table.json'), 'utf8'),
) as { area: string; cases: RosterTableCase[] }

/**
 * 与 spec/conformance/roster-table.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case table-basic
  'table-basic',
  // @case table-no-header
  'table-no-header',
  // @case table-ragged
  'table-ragged',
  // @case table-trailing-empty
  'table-trailing-empty',
  // @case table-all-empty
  'table-all-empty',
  // @case table-dup-headers
  'table-dup-headers',
  // @case table-header-only
  'table-header-only',
] as const
describe('roster-table', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const actual = tableToRoster(
        testCase.input.matrix,
        testCase.input.hasHeader,
        testCase.input.source,
      )
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
