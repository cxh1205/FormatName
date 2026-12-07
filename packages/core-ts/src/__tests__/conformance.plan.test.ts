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

/**
 * 与 spec/conformance/plan.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case plan-basic
  'plan-basic',
  // @case plan-unmapped
  'plan-unmapped',
  // @case plan-empty-target
  'plan-empty-target',
  // @case plan-same-name
  'plan-same-name',
  // @case plan-duplicate-suffix
  'plan-duplicate-suffix',
  // @case plan-suffix-with-extension
  'plan-suffix-with-extension',
  // @case plan-suffix-no-extension
  'plan-suffix-no-extension',
  // @case plan-case-insensitive-collision
  'plan-case-insensitive-collision',
  // @case plan-collision-with-unchanged-file
  'plan-collision-with-unchanged-file',
  // @case plan-swap
  'plan-swap',
  // @case plan-custom-name
  'plan-custom-name',
  // @case plan-custom-illegal
  'plan-custom-illegal',
  // @case plan-long-base
  'plan-long-base',
  // @case plan-order
  'plan-order',
  // @case plan-conflict-skip
  'plan-conflict-skip',
  // @case plan-conflict-fail
  'plan-conflict-fail',
  // @case plan-duplicate-count
  'plan-duplicate-count',
  // @case plan-default-conflict-suffix
  'plan-default-conflict-suffix',
  // @case plan-custom-priority
  'plan-custom-priority',
  // @case plan-mixed-problems
  'plan-mixed-problems',
  // @case plan-skip-unchanged-collision
  'plan-skip-unchanged-collision',
] as const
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
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
