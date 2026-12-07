/**
 * 关键词推荐一致性测试。
 *
 * 夹具：spec/conformance/keyword-recommend.json（18 个 case，索引见 spec/keyword-policy.md §7.2）。
 * 契约：spec/keyword-policy.md。
 *
 * 逐 case 全量比对返回值（含 `policy` 字段），断言处用 `// @case <id>` 标注，
 * 供 scripts/check-parity.mjs 收集 case 覆盖情况。
 */

import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { recommendKeywords } from '../keywordPolicy'
import type { KeywordPolicy, KeywordRecommendation, RosterColumnStats } from '../types'

/** 夹具里的一条 case。 */
interface ConformanceCase {
  id: string
  note?: string
  input: {
    stats: RosterColumnStats[]
    policy?: Partial<KeywordPolicy>
  }
  expected: KeywordRecommendation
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
      new URL('../../../../spec/conformance/keyword-recommend.json', moduleUrl),
    ),
    'utf8',
  ),
) as { area: string; cases: ConformanceCase[] }

/** 本文件断言覆盖的 case id（与下面的 `it` 一一对应）。 */
const COVERED_CASE_IDS = [
  'rec-id-first',
  'rec-name-only',
  'rec-all-unique-columns',
  'rec-skip-serial',
  'rec-skip-short-numeric',
  'rec-skip-date',
  'rec-skip-long-text',
  'rec-short-numeric-boundary',
  'rec-long-text-boundary',
  'rec-id-name-both',
  'rec-english-headers',
  'rec-fallback-unique',
  'rec-none',
  'rec-empty-column-ignored',
  'policy-max-columns',
  'policy-include-duplicates',
  'policy-custom-thresholds',
  'policy-numbering-quality',
] as const

/** 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。 */
function loadCase(id: string): ConformanceCase {
  const found = fixture.cases.find((item) => item.id === id)
  if (!found) throw new Error(`夹具里没有 case：${id}`)
  return found
}

/**
 * 与 spec/conformance/keyword-recommend.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case rec-id-first
  'rec-id-first',
  // @case rec-name-only
  'rec-name-only',
  // @case rec-all-unique-columns
  'rec-all-unique-columns',
  // @case rec-skip-serial
  'rec-skip-serial',
  // @case rec-skip-short-numeric
  'rec-skip-short-numeric',
  // @case rec-skip-date
  'rec-skip-date',
  // @case rec-skip-long-text
  'rec-skip-long-text',
  // @case rec-short-numeric-boundary
  'rec-short-numeric-boundary',
  // @case rec-long-text-boundary
  'rec-long-text-boundary',
  // @case rec-id-name-both
  'rec-id-name-both',
  // @case rec-english-headers
  'rec-english-headers',
  // @case rec-fallback-unique
  'rec-fallback-unique',
  // @case rec-none
  'rec-none',
  // @case rec-empty-column-ignored
  'rec-empty-column-ignored',
  // @case policy-max-columns
  'policy-max-columns',
  // @case policy-include-duplicates
  'policy-include-duplicates',
  // @case policy-custom-thresholds
  'policy-custom-thresholds',
  // @case policy-numbering-quality
  'policy-numbering-quality',
] as const
describe(`关键词推荐一致性（${fixture.area}）`, () => {
  it('rec-id-first：号码类列排在姓名类列之前', () => {
    const testCase = loadCase('rec-id-first')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-name-only：只有姓名类被推荐，有重复值的列既不推荐也不进 skipped', () => {
    const testCase = loadCase('rec-name-only')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-all-unique-columns：所有无重复值的列都推荐，不再限制 3 列', () => {
    const testCase = loadCase('rec-all-unique-columns')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-skip-serial：序号类表头按 SERIAL 跳过', () => {
    const testCase = loadCase('rec-skip-serial')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-skip-short-numeric：SHORT_NUMERIC 早于号码类判定', () => {
    const testCase = loadCase('rec-skip-short-numeric')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-skip-date：日期 / 时间类表头按 DATE 跳过（取值唯一也跳）', () => {
    const testCase = loadCase('rec-skip-date')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-skip-long-text：无重复但超长的文本列按 LONG_TEXT 跳过', () => {
    const testCase = loadCase('rec-skip-long-text')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-short-numeric-boundary：阈值 3，3 位跳过、4 位保留', () => {
    const testCase = loadCase('rec-short-numeric-boundary')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-long-text-boundary：阈值 24，24 码点保留、25 码点跳过', () => {
    const testCase = loadCase('rec-long-text-boundary')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-id-name-both：同时命中姓名与号码正则时按姓名判定', () => {
    const testCase = loadCase('rec-id-name-both')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-english-headers：英文表头的归类与跳过', () => {
    const testCase = loadCase('rec-english-headers')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-fallback-unique：三类皆空但 usable 非空时兜底', () => {
    const testCase = loadCase('rec-fallback-unique')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-none：没有可用列时返回空推荐', () => {
    const testCase = loadCase('rec-none')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('rec-empty-column-ignored：unique = 0 的列既不推荐也不进 skipped', () => {
    const testCase = loadCase('rec-empty-column-ignored')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('policy-max-columns：maxColumns 截断最终推荐列数', () => {
    const testCase = loadCase('policy-max-columns')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('policy-include-duplicates：includeDuplicateColumns 把重复列追加在末尾', () => {
    const testCase = loadCase('policy-include-duplicates')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('policy-custom-thresholds：自定义 shortNumericDigits 与 longTextLimit', () => {
    const testCase = loadCase('policy-custom-thresholds')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('policy-numbering-quality：numbering = quality 时整体按 byQuality 排序', () => {
    const testCase = loadCase('policy-numbering-quality')
    expect(recommendKeywords(testCase.input.stats, testCase.input.policy)).toEqual(
      testCase.expected,
    )
  })

  it('夹具里的每个 case 都有对应断言', () => {
    expect([...fixture.cases.map((item) => item.id)].sort()).toEqual(
      [...COVERED_CASE_IDS].sort(),
    )
  })

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
