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

describe('matching', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const actual = matchFiles(
        testCase.input.entries,
        testCase.input.roster,
        testCase.input.keywords,
        testCase.input.segments,
      )
      // @case matching
      expect(actual).toEqual(testCase.expected)
    })
  }
})
