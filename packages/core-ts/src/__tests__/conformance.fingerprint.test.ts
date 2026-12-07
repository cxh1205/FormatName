/**
 * 花名册指纹一致性测试。
 *
 * 夹具：spec/conformance/fingerprint.json（7 个 case）。
 * 契约：spec/state-schema.md §7。
 *
 * 逐 case 全量比对指纹，断言处用 `// @case <id>` 标注，
 * 供 scripts/check-parity.mjs 收集 case 覆盖情况。
 */

import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { fingerprintOf, rosterFingerprint } from '../fingerprint'
import type { RosterData } from '../types'

/** 夹具里的一条 case。 */
interface ConformanceCase {
  id: string
  note?: string
  input: {
    roster: RosterData
  }
  expected: {
    fingerprint: string
  }
}

/**
 * 取本文件的绝对 URL。
 *
 * 这里刻意把 `import.meta.url` 先存进变量：Vite 的 asset-import-meta-url 插件会把
 * `new URL('字面量', import.meta.url)` 改写成 http 资源地址，fileURLToPath 会因此报错；
 * 换成变量后仍然按「相对本文件」定位夹具。
 */
const moduleUrl = import.meta.url

const fixture = JSON.parse(
  readFileSync(
    fileURLToPath(
      new URL('../../../../spec/conformance/fingerprint.json', moduleUrl),
    ),
    'utf8',
  ),
) as { area: string; cases: ConformanceCase[] }

/** 本文件断言覆盖的 case id（与下面的 `it` 一一对应）。 */
const COVERED_CASE_IDS = [
  'fp-basic',
  'fp-source-independent',
  'fp-differs-on-cell',
  'fp-utf8',
  'fp-rows-count',
  'fp-separator-collision',
  'fp-separator-collision-alt',
] as const

/** 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。 */
function loadCase(id: string): ConformanceCase {
  const found = fixture.cases.find((item) => item.id === id)
  if (!found) throw new Error(`夹具里没有 case：${id}`)
  return found
}

/**
 * 与 spec/conformance/fingerprint.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case fp-basic
  'fp-basic',
  // @case fp-source-independent
  'fp-source-independent',
  // @case fp-differs-on-cell
  'fp-differs-on-cell',
  // @case fp-utf8
  'fp-utf8',
  // @case fp-rows-count
  'fp-rows-count',
  // @case fp-separator-collision
  'fp-separator-collision',
  // @case fp-separator-collision-alt
  'fp-separator-collision-alt',
] as const
describe(`花名册指纹一致性（${fixture.area}）`, () => {
  it('fp-basic：表头与两行数据的指纹', () => {
    const testCase = loadCase('fp-basic')
    expect({ fingerprint: rosterFingerprint(testCase.input.roster) }).toEqual(testCase.expected)
  })

  it('fp-source-independent：同一内容不同来源同指纹', () => {
    const testCase = loadCase('fp-source-independent')
    expect({ fingerprint: rosterFingerprint(testCase.input.roster) }).toEqual(testCase.expected)
  })

  it('fp-differs-on-cell：单元格内容变化必然改变指纹', () => {
    const testCase = loadCase('fp-differs-on-cell')
    expect({ fingerprint: rosterFingerprint(testCase.input.roster) }).toEqual(testCase.expected)
  })

  it('fp-utf8：中文与 emoji 按 UTF-8 字节参与哈希', () => {
    const testCase = loadCase('fp-utf8')
    // @case fp-utf8
    expect({ fingerprint: rosterFingerprint(testCase.input.roster) }).toEqual(testCase.expected)
  })

  it('fp-rows-count：指纹后缀是数据行数（不含表头行）', () => {
    const testCase = loadCase('fp-rows-count')
    expect({ fingerprint: rosterFingerprint(testCase.input.roster) }).toEqual(testCase.expected)
  })

  it('fp-separator-collision：分隔符歧义靠行数后缀区分', () => {
    const testCase = loadCase('fp-separator-collision')
    expect({ fingerprint: rosterFingerprint(testCase.input.roster) }).toEqual(testCase.expected)
  })

  it('fp-separator-collision-alt：载荷相同但行数不同，后缀不同', () => {
    const testCase = loadCase('fp-separator-collision-alt')
    expect({ fingerprint: rosterFingerprint(testCase.input.roster) }).toEqual(testCase.expected)
  })

  it('夹具里的每个 case 都有对应断言', () => {
    expect([...fixture.cases.map((item) => item.id)].sort()).toEqual(
      [...COVERED_CASE_IDS].sort(),
    )
  })
})

describe('指纹的白盒补充', () => {
  it('fingerprintOf 是 rosterFingerprint 的别名', () => {
    const roster: RosterData = {
      headers: ['姓名'],
      rows: [['张三']],
      source: 'csv',
    }
    expect(fingerprintOf(roster)).toBe(rosterFingerprint(roster))
  })

  it('空花名册的后缀是 :0', () => {
    const fingerprint = rosterFingerprint({ headers: [], rows: [], source: 'csv' })
    expect(fingerprint.endsWith(':0')).toBe(true)
  })

  it('hex 小写且无前导零填充', () => {
    const fingerprint = rosterFingerprint({ headers: ['a'], rows: [], source: 'csv' })
    const hex = fingerprint.slice(0, fingerprint.indexOf(':'))
    expect(hex).toMatch(/^[0-9a-f]+$/)
    expect(hex.startsWith('0')).toBe(false)
  })

  it('source 不参与指纹计算', () => {
    const base = { headers: ['姓名'], rows: [['张三'], ['李四']] }
    expect(rosterFingerprint({ ...base, source: 'csv' })).toBe(
      rosterFingerprint({ ...base, source: 'clipboard-html' }),
    )
  })

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
