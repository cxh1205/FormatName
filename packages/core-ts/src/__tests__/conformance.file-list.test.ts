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

/**
 * 与 spec/conformance/file-list.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case filelist-split-and-trim
  'filelist-split-and-trim',
  // @case filelist-blank-lines
  'filelist-blank-lines',
  // @case filelist-crlf
  'filelist-crlf',
  // @case filelist-cr-only
  'filelist-cr-only',
  // @case filelist-path-prefix
  'filelist-path-prefix',
  // @case filelist-dedupe
  'filelist-dedupe',
  // @case filelist-empty-input
  'filelist-empty-input',
  // @case filelist-basename-posix
  'filelist-basename-posix',
  // @case filelist-basename-windows
  'filelist-basename-windows',
  // @case filelist-basename-plain
  'filelist-basename-plain',
  // @case filelist-basename-blank
  'filelist-basename-blank',
  // @case filelist-basename-trailing-separator
  'filelist-basename-trailing-separator',
  // @case filelist-extension
  'filelist-extension',
  // @case filelist-extension-no-dot
  'filelist-extension-no-dot',
  // @case filelist-extension-leading-dot
  'filelist-extension-leading-dot',
  // @case filelist-extension-trailing-dot
  'filelist-extension-trailing-dot',
  // @case filelist-extension-multi-dot
  'filelist-extension-multi-dot',
  // @case filelist-strip-extension
  'filelist-strip-extension',
  // @case filelist-strip-extension-multi-dot
  'filelist-strip-extension-multi-dot',
  // @case filelist-strip-extension-no-dot
  'filelist-strip-extension-no-dot',
  // @case filelist-strip-extension-leading-dot
  'filelist-strip-extension-leading-dot',
  // @case filelist-strip-extension-trailing-dot
  'filelist-strip-extension-trailing-dot',
  // @case filelist-format-bytes
  'filelist-format-bytes',
  // @case filelist-format-bytes-kb
  'filelist-format-bytes-kb',
  // @case filelist-format-bytes-mb
  'filelist-format-bytes-mb',
  // @case filelist-format-bytes-unknown
  'filelist-format-bytes-unknown',
  // @case naturalsort-basic
  'naturalsort-basic',
  // @case naturalsort-numeric-in-cjk
  'naturalsort-numeric-in-cjk',
  // @case naturalsort-number-before-text
  'naturalsort-number-before-text',
  // @case naturalsort-leading-zeros
  'naturalsort-leading-zeros',
  // @case naturalsort-case
  'naturalsort-case',
  // @case naturalsort-case-order
  'naturalsort-case-order',
  // @case naturalsort-cjk
  'naturalsort-cjk',
  // @case naturalsort-stability
  'naturalsort-stability',
  // @case naturalsort-sort-by-field
  'naturalsort-sort-by-field',
  // @case naturalsort-chunk-count
  'naturalsort-chunk-count',
  // @case naturalsort-equal
  'naturalsort-equal',
  // @case filename-illegal-chars
  'filename-illegal-chars',
  // @case filename-illegal-chars-all
  'filename-illegal-chars-all',
  // @case filename-illegal-chars-mixed
  'filename-illegal-chars-mixed',
  // @case filename-illegal-chars-none
  'filename-illegal-chars-none',
  // @case filename-control-chars
  'filename-control-chars',
  // @case filename-display-char
  'filename-display-char',
  // @case filename-illegal-chars-label
  'filename-illegal-chars-label',
  // @case filename-has-illegal-chars
  'filename-has-illegal-chars',
  // @case filename-has-illegal-chars-false
  'filename-has-illegal-chars-false',
  // @case filename-column-issues
  'filename-column-issues',
  // @case filename-column-issues-empty
  'filename-column-issues-empty',
  // @case filename-column-issues-no-rows
  'filename-column-issues-no-rows',
  // @case filename-column-issues-missing-cell
  'filename-column-issues-missing-cell',
  // @case filename-column-issues-duplicate-header
  'filename-column-issues-duplicate-header',
] as const
describe('file-list', () => {
  for (const testCase of fixture.cases) {
    it(testCase.id, () => {
      const actual = run(testCase)
      expect(actual).toEqual(testCase.expected)
    })
  }

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
