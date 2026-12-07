/**
 * file-list 的一致性测试：读 spec/conformance/file-list.json，逐 id 断言。
 * Rust 端 crates/core/tests/conformance_file_list.rs 读同一份夹具。
 */

import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { basenameOf, extensionOf, formatBytes, parseFileList, stripExtension } from '../fileList'
import { naturalCompare, naturalSortBy } from '../naturalSort'
import {
  displayChar,
  findColumnIssues,
  hasIllegalChars,
  illegalCharsIn,
  illegalCharsLabel,
} from '../filename'
import type { RosterData } from '../types'

interface FileListCase {
  id: string
  note: string
  input: Record<string, unknown>
  expected: Record<string, unknown>
}

const fixture = JSON.parse(
  readFileSync(join(process.cwd(), 'spec/conformance/file-list.json'), 'utf8'),
) as { area: string; cases: FileListCase[] }

/** 每个 case 只调用一个函数，这里按输入形状分派。 */
function run(testCase: FileListCase): unknown {
  const input = testCase.input
  if (typeof input.text === 'string') return { entries: parseFileList(input.text) }
  if (typeof input.line === 'string') return { basename: basenameOf(input.line) }
  if (typeof input.name === 'string') {
    if (testCase.id.startsWith('filelist-strip-extension')) {
      return { name: stripExtension(input.name) }
    }
    return { extension: extensionOf(input.name) }
  }
  if ('bytes' in input) {
    return { text: formatBytes(input.bytes === null ? undefined : (input.bytes as number)) }
  }
  if (Array.isArray(input.names)) {
    return { order: naturalSortBy(input.names as string[], (item) => item) }
  }
  if (Array.isArray(input.items)) {
    const selectBy = input.selectBy as string
    const items = input.items as Array<Record<string, unknown>>
    return { order: naturalSortBy(items, (item) => String(item[selectBy])) }
  }
  if (typeof input.left === 'string' && typeof input.right === 'string') {
    const compared = naturalCompare(input.left, input.right)
    return { result: compared === 0 ? 0 : compared > 0 ? 1 : -1 }
  }
  if (typeof input.char === 'string') return { text: displayChar(input.char) }
  if (Array.isArray(input.chars)) return { label: illegalCharsLabel(input.chars as string[]) }
  if ('roster' in input) {
    const issues = findColumnIssues((input.roster ?? null) as RosterData | null)
    return { issues: [...issues.values()] }
  }
  if (typeof input.value === 'string') {
    if (testCase.id.startsWith('filename-has-illegal-chars')) {
      return { result: hasIllegalChars(input.value) }
    }
    return { chars: illegalCharsIn(input.value) }
  }
  throw new Error(`夹具 ${testCase.id} 的输入形状无法识别`)
}

describe('file-list', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const actual = run(testCase)
      // @case file-list
      expect(actual).toEqual(testCase.expected)
    })
  }
})
