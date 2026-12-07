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

describe('keywords-stats', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const roster: RosterData = {
        headers: testCase.input.headers,
        rows: testCase.input.rows,
        source: 'csv',
      }
      const actual = columnStats(roster)
      // @case keywords-stats
      expect(actual).toEqual(testCase.expected)
    })
  }
})
