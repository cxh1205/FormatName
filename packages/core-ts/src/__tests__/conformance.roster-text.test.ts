/**
 * roster-text 的一致性测试：读 spec/conformance/roster-text.json，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_roster_text.rs 读同一份夹具。
 */

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { parseDelimitedText, tableToRoster } from '../roster'
import type { RosterData, RosterSource } from '../types'

interface RosterTextCase {
  id: string
  note: string
  input: {
    fileName?: string
    text: string
    delimiter: string | null
    hasHeader: boolean
  }
  expected: RosterData | null
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/roster-text.json'), 'utf8'),
) as { area: string; cases: RosterTextCase[] }

/** 按文件扩展名判定来源（spec/roster-normalization.md §8.1）。 */
function sourceOf(fileName: string | undefined): RosterSource {
  if (!fileName) return 'clipboard-text'
  return fileName.toLowerCase().endsWith('.csv') ? 'csv' : 'clipboard-text'
}

/**
 * 与 spec/conformance/roster-text.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case csv-basic
  'csv-basic',
  // @case tsv-basic
  'tsv-basic',
  // @case semicolon
  'semicolon',
  // @case pipe
  'pipe',
  // @case delimiter-tie
  'delimiter-tie',
  // @case quoted-fields
  'quoted-fields',
  // @case quoted-newline
  'quoted-newline',
  // @case crlf
  'crlf',
  // @case bom
  'bom',
  // @case blank-lines
  'blank-lines',
  // @case trailing-empty-columns
  'trailing-empty-columns',
  // @case ragged-rows
  'ragged-rows',
  // @case empty-input
  'empty-input',
  // @case header-only
  'header-only',
  // @case no-header
  'no-header',
  // @case dup-headers
  'dup-headers',
  // @case blank-header
  'blank-header',
  // @case zero-width
  'zero-width',
  // @case delimiter-override
  'delimiter-override',
  // @case text-blank-only
  'text-blank-only',
  // @case text-quoted-crlf
  'text-quoted-crlf',
] as const
describe('roster-text', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const delimiter = testCase.input.delimiter ?? undefined
      const matrix = parseDelimitedText(testCase.input.text, delimiter)
      const actual = tableToRoster(matrix, testCase.input.hasHeader, sourceOf(testCase.input.fileName))
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
