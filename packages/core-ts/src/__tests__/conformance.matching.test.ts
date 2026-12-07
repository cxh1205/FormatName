/**
 * matching 的一致性测试：读 spec/conformance/matching.json，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_matching.rs 读同一份夹具。
 */

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { matchFiles } from '../matching'
import type { FormatSegment, RosterData } from '../types'

interface MatchingCase {
  id: string
  note: string
  input: {
    entries: string[]
    roster: RosterData | null
    keywords: string[]
    segments: FormatSegment[]
  }
  expected: Array<{
    fileName: string
    rowIndex: number
    status: 'matched' | 'unmatched' | 'duplicate'
    candidateRows: number[]
    matchedKeywords: string[]
    newName?: string
  }>
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/matching.json'), 'utf8'),
) as { area: string; cases: MatchingCase[] }

/**
 * 与 spec/conformance/matching.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case match-exact-name
  'match-exact-name',
  // @case match-id-in-name
  'match-id-in-name',
  // @case match-case-insensitive
  'match-case-insensitive',
  // @case match-separator-insensitive
  'match-separator-insensitive',
  // @case match-fullwidth
  'match-fullwidth',
  // @case match-numeric-boundary
  'match-numeric-boundary',
  // @case match-numeric-boundary-edge
  'match-numeric-boundary-edge',
  // @case match-extension-ignored
  'match-extension-ignored',
  // @case match-priority
  'match-priority',
  // @case match-count-beats-priority
  'match-count-beats-priority',
  // @case match-duplicate-candidates
  'match-duplicate-candidates',
  // @case match-cross-file-conflict
  'match-cross-file-conflict',
  // @case match-unmatched
  'match-unmatched',
  // @case match-empty-keywords
  'match-empty-keywords',
  // @case match-null-roster
  'match-null-roster',
  // @case match-unknown-keyword
  'match-unknown-keyword',
  // @case match-empty-value
  'match-empty-value',
  // @case match-whitespace-in-value
  'match-whitespace-in-value',
  // @case match-emoji-name
  'match-emoji-name',
  // @case match-new-name-generated
  'match-new-name-generated',
  // @case match-keyword-not-in-roster-mixed
  'match-keyword-not-in-roster-mixed',
  // @case match-fullwidth-digits-not-folded
  'match-fullwidth-digits-not-folded',
  // @case match-new-name-truncate-codepoints
  'match-new-name-truncate-codepoints',
  // @case match-value-contains-separator
  'match-value-contains-separator',
  // @case match-numeric-boundary-multi-keyword
  'match-numeric-boundary-multi-keyword',
] as const
describe('matching', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const actual = matchFiles(
        testCase.input.entries,
        testCase.input.roster,
        testCase.input.keywords,
        testCase.input.segments,
      )
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
