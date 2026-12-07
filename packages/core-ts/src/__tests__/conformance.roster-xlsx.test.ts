/**
 * roster-xlsx 的一致性测试：读 spec/conformance/roster-xlsx.json 与二进制夹具，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_roster_xlsx.rs 读同一份夹具。
 */

import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { rosterFromWorkbook } from '../xlsx'
import type { RosterData } from '../types'

interface RosterXlsxCase {
  id: string
  note: string
  input: { fixture: string; hasHeader: boolean; sheet: string | number | null }
  expected: RosterData | null
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/roster-xlsx.json'), 'utf8'),
) as { area: string; cases: RosterXlsxCase[] }

/** 夹具文件可能是 .xlsx 或 .xls，按存在性挑选。 */
function fixtureBytes(name: string): ArrayBuffer {
  const base = join(process.cwd(), 'spec/fixtures/roster')
  for (const extension of ['.xlsx', '.xls']) {
    const path = join(base, `${name}${extension}`)
    if (existsSync(path)) {
      const buffer = readFileSync(path)
      return buffer.buffer.slice(
        buffer.byteOffset,
        buffer.byteOffset + buffer.byteLength,
      ) as ArrayBuffer
    }
  }
  throw new Error(`找不到花名册夹具：${name}`)
}

describe('roster-xlsx', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, async () => {
      const actual = await rosterFromWorkbook(fixtureBytes(testCase.input.fixture), {
        hasHeader: testCase.input.hasHeader,
        sheet: testCase.input.sheet,
      })
      // @case roster-xlsx
      expect(actual).toEqual(testCase.expected)
    })
  }
})
