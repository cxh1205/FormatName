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

describe('roster-table', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const actual = tableToRoster(
        testCase.input.matrix,
        testCase.input.hasHeader,
        testCase.input.source,
      )
      // @case roster-table
      expect(actual).toEqual(testCase.expected)
    })
  }
})
