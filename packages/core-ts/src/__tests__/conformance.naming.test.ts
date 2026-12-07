/**
 * naming 的一致性测试：读 spec/conformance/naming.json，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_naming.rs 读同一份夹具。
 */

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { buildNamePreviews, buildNewName, sanitizeFileName } from '../naming'
import type { FormatSegment, RosterData } from '../types'

interface NamingCase {
  id: string
  note: string
  input: {
    name?: string
    segments?: FormatSegment[]
    values?: Record<string, string>
    roster?: RosterData
    limit?: number
  }
  expected: { newName: string; duplicateGroups?: number }
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/naming.json'), 'utf8'),
) as { area: string; cases: NamingCase[] }

/**
 * 与 spec/conformance/naming.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case name-basic
  'name-basic',
  // @case name-trailing-separator
  'name-trailing-separator',
  // @case name-missing-field
  'name-missing-field',
  // @case name-illegal-chars
  'name-illegal-chars',
  // @case name-whitespace-collapse
  'name-whitespace-collapse',
  // @case name-trim-dots
  'name-trim-dots',
  // @case name-truncate-120-codepoints
  'name-truncate-120-codepoints',
  // @case name-empty-result
  'name-empty-result',
  // @case name-preview-duplicates
  'name-preview-duplicates',
  // @case name-field-trim
  'name-field-trim',
  // @case name-no-segments
  'name-no-segments',
] as const
describe('naming', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const input = testCase.input
      let actual: { newName: string; duplicateGroups?: number }
      if (typeof input.name === 'string') {
        // 直接清洗一个文件名主体。
        actual = { newName: sanitizeFileName(input.name) }
      } else if (input.roster) {
        // 预览：取第一行的新名字与全部行的重名组数。
        const preview = buildNamePreviews(input.roster, input.segments ?? [], input.limit ?? 8)
        actual = {
          newName: preview.rows[0]?.newName ?? '',
          duplicateGroups: preview.duplicateGroups,
        }
      } else {
        actual = { newName: buildNewName(input.segments ?? [], input.values ?? {}) }
      }
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
