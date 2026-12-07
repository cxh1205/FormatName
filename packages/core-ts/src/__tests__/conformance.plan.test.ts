/**
 * plan 的一致性测试：读 spec/conformance/plan.json，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_plan.rs 读同一份夹具。
 */

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { buildRenamePlan } from '../renamePlan'
import type { ConflictPolicy, FormatSegment, MappingPair, RosterData } from '../types'

interface PlanCase {
  id: string
  note: string
  input: {
    entries: string[]
    mappings: MappingPair[]
    roster: RosterData | null
    segments: FormatSegment[]
    onConflict?: ConflictPolicy
  }
  expected: {
    pairs: Array<{ from: string; to: string }>
    problems: Array<{ code: string; fileName?: string }>
    duplicateCount: number
  }
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/plan.json'), 'utf8'),
) as { area: string; cases: PlanCase[] }

describe('plan', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const result = buildRenamePlan(
        testCase.input.entries,
        testCase.input.mappings,
        testCase.input.roster,
        testCase.input.segments,
        testCase.input.onConflict ?? 'suffix',
      )
      const actual = {
        pairs: result.pairs,
        problems: result.problems,
        duplicateCount: result.duplicateCount,
      }
      // @case plan
      expect(actual).toEqual(testCase.expected)
    })
  }
})
