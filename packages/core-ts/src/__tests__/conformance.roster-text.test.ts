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

describe('roster-text', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const delimiter = testCase.input.delimiter ?? undefined
      const matrix = parseDelimitedText(testCase.input.text, delimiter)
      const actual = tableToRoster(matrix, testCase.input.hasHeader, sourceOf(testCase.input.fileName))
      // @case roster-text
      expect(actual).toEqual(testCase.expected)
    })
  }
})
