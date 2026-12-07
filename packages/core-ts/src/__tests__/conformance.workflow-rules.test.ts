/**
 * 六步工作流规则一致性测试。
 *
 * 夹具：spec/conformance/workflow-rules.json（18 个 case，id 清单见 spec/workflow-rules.md §11.2）。
 * 契约：spec/workflow-rules.md（唯一权威）。
 *
 * 逐 case 全量比对返回值（eval 类比对完整 WorkflowEvaluation，reset 类比对完整 WorkflowState），
 * 断言处用 `// @case <id>` 标注，供 scripts/check-parity.mjs 收集 case 覆盖情况。
 */

import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import {
  advanceBlockReason,
  clampStepToData,
  evaluate,
  furthestReachableStep,
  resetAfterFileSourceChange,
  resetAfterFormatChange,
  resetAfterKeywordChange,
  resetAfterRosterChange,
  type WorkflowEvaluation,
} from '../workflowRules'
import type { FileSourceState, FormatSegment, RosterData, WorkflowState } from '../types'

/** 夹具里的一条 case。 */
interface ConformanceCase {
  id: string
  note?: string
  input: {
    state: WorkflowState
    /** 出现它 → resetAfterRosterChange */
    nextRoster?: RosterData
    /** 出现它 → resetAfterKeywordChange */
    keywords?: string[]
    /** 出现它 → resetAfterFormatChange */
    segments?: FormatSegment[]
    /** 出现它 → resetAfterFileSourceChange */
    fileSource?: FileSourceState
  }
  /** eval 类：完整 WorkflowEvaluation；reset 类：完整 WorkflowState 或 null。 */
  expected: WorkflowEvaluation | WorkflowState | null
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
      new URL('../../../../spec/conformance/workflow-rules.json', moduleUrl),
    ),
    'utf8',
  ),
) as { area: string; cases: ConformanceCase[] }

/** 本文件断言覆盖的 case id（与下面的 `it` 一一对应）。 */
const COVERED_CASE_IDS = [
  'eval-step1-no-roster',
  'eval-step2-no-keyword',
  'eval-step3-no-field',
  'eval-step4-no-files-folder',
  'eval-step4-no-files-pasted',
  'eval-step5-unmapped',
  'eval-step6-always-null',
  'eval-furthest-reachable',
  'eval-clamp',
  'reset-roster-changed',
  'reset-roster-same-fingerprint',
  'reset-roster-keeps-filesource',
  'reset-keyword-clears-format-keeps-mappings',
  'reset-format-keeps-files-and-mappings',
  'reset-filesource-clears-mappings',
  'reset-no-forward',
  'rules-all-mapped-custom-name',
  'reset-roster-from-step1-goes-step2',
] as const

/** 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。 */
function loadCase(id: string): ConformanceCase {
  const found = fixture.cases.find((item) => item.id === id)
  if (!found) throw new Error(`夹具里没有 case：${id}`)
  return found
}

/**
 * 与 spec/conformance/workflow-rules.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case eval-step1-no-roster
  'eval-step1-no-roster',
  // @case eval-step2-no-keyword
  'eval-step2-no-keyword',
  // @case eval-step3-no-field
  'eval-step3-no-field',
  // @case eval-step4-no-files-folder
  'eval-step4-no-files-folder',
  // @case eval-step4-no-files-pasted
  'eval-step4-no-files-pasted',
  // @case eval-step5-unmapped
  'eval-step5-unmapped',
  // @case eval-step6-always-null
  'eval-step6-always-null',
  // @case eval-furthest-reachable
  'eval-furthest-reachable',
  // @case eval-clamp
  'eval-clamp',
  // @case reset-roster-changed
  'reset-roster-changed',
  // @case reset-roster-same-fingerprint
  'reset-roster-same-fingerprint',
  // @case reset-roster-keeps-filesource
  'reset-roster-keeps-filesource',
  // @case reset-keyword-clears-format-keeps-mappings
  'reset-keyword-clears-format-keeps-mappings',
  // @case reset-format-keeps-files-and-mappings
  'reset-format-keeps-files-and-mappings',
  // @case reset-filesource-clears-mappings
  'reset-filesource-clears-mappings',
  // @case reset-no-forward
  'reset-no-forward',
  // @case rules-all-mapped-custom-name
  'rules-all-mapped-custom-name',
  // @case reset-roster-from-step1-goes-step2
  'reset-roster-from-step1-goes-step2',
] as const
describe(`工作流规则一致性（${fixture.area}）`, () => {
  it('eval-step1-no-roster：没有花名册时阻塞前进，码为 NO_ROSTER', () => {
    const testCase = loadCase('eval-step1-no-roster')
    // @case eval-step1-no-roster
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-step2-no-keyword：一个关键词都没选时阻塞前进，码为 NO_KEYWORD', () => {
    const testCase = loadCase('eval-step2-no-keyword')
    // @case eval-step2-no-keyword
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-step3-no-field：格式里只有分隔符时阻塞前进，码为 NO_FORMAT_FIELD', () => {
    const testCase = loadCase('eval-step3-no-field')
    // @case eval-step3-no-field
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-step4-no-files-folder：选了文件夹但清单为空时阻塞前进，码为 NO_FILES', () => {
    const testCase = loadCase('eval-step4-no-files-folder')
    // @case eval-step4-no-files-folder
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-step4-no-files-pasted：粘贴清单为空时同样是 NO_FILES，core 不区分模式', () => {
    const testCase = loadCase('eval-step4-no-files-pasted')
    // @case eval-step4-no-files-pasted
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-step5-unmapped：还有文件没映射时阻塞前进，码为 UNMAPPED_FILES', () => {
    const testCase = loadCase('eval-step5-unmapped')
    // @case eval-step5-unmapped
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-step6-always-null：第 6 步没有下一步，blockReason 恒为 null、canAdvance 恒为 false', () => {
    const testCase = loadCase('eval-step6-always-null')
    // @case eval-step6-always-null
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-furthest-reachable：数据齐全时最远可达第 6 步，钳制结果仍是当前步骤', () => {
    const testCase = loadCase('eval-furthest-reachable')
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('eval-clamp：停在第 6 步但关键词被清空时钳制回第 2 步，最远可达不压低当前步骤', () => {
    const testCase = loadCase('eval-clamp')
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('reset-roster-changed：指纹变化时落到第 2 步，清空关键词 / 格式 / 映射', () => {
    const testCase = loadCase('reset-roster-changed')
    expect(resetAfterRosterChange(testCase.input.state, testCase.input.nextRoster!)).toEqual(
      testCase.expected,
    )
  })

  it('reset-roster-same-fingerprint：指纹相同（内容相同、来源不同）时返回 null', () => {
    const testCase = loadCase('reset-roster-same-fingerprint')
    expect(resetAfterRosterChange(testCase.input.state, testCase.input.nextRoster!)).toEqual(
      testCase.expected,
    )
  })

  it('reset-roster-keeps-filesource：替换花名册保留第 4 步的文件来源', () => {
    const testCase = loadCase('reset-roster-keeps-filesource')
    expect(resetAfterRosterChange(testCase.input.state, testCase.input.nextRoster!)).toEqual(
      testCase.expected,
    )
  })

  it('reset-keyword-clears-format-keeps-mappings：改关键词退到第 3 步，清空格式、保留映射', () => {
    const testCase = loadCase('reset-keyword-clears-format-keeps-mappings')
    expect(resetAfterKeywordChange(testCase.input.state, testCase.input.keywords!)).toEqual(
      testCase.expected,
    )
  })

  it('reset-format-keeps-files-and-mappings：改格式退到第 4 步，文件清单与映射都保留', () => {
    const testCase = loadCase('reset-format-keeps-files-and-mappings')
    expect(resetAfterFormatChange(testCase.input.state, testCase.input.segments!)).toEqual(
      testCase.expected,
    )
  })

  it('reset-filesource-clears-mappings：更换文件来源退到第 5 步，清空映射、保留关键词与格式', () => {
    const testCase = loadCase('reset-filesource-clears-mappings')
    expect(resetAfterFileSourceChange(testCase.input.state, testCase.input.fileSource!)).toEqual(
      testCase.expected,
    )
  })

  it('reset-no-forward：重置只回退、不自动前进，停在第 2 步改关键词仍是第 2 步', () => {
    const testCase = loadCase('reset-no-forward')
    expect(resetAfterKeywordChange(testCase.input.state, testCase.input.keywords!)).toEqual(
      testCase.expected,
    )
  })

  it('rules-all-mapped-custom-name：自定义名称（rowIndex = -1）也算已映射', () => {
    const testCase = loadCase('rules-all-mapped-custom-name')
    expect(evaluate(testCase.input.state)).toEqual(testCase.expected)
  })

  it('reset-roster-from-step1-goes-step2：第 1 步确认新花名册落到第 2 步（唯一例外）', () => {
    const testCase = loadCase('reset-roster-from-step1-goes-step2')
    // @case reset-roster-from-step1-goes-step2
    expect(resetAfterRosterChange(testCase.input.state, testCase.input.nextRoster!)).toEqual(
      testCase.expected,
    )
  })

  it('夹具里的每个 case 都有对应断言', () => {
    expect([...fixture.cases.map((item) => item.id)].sort()).toEqual(
      [...COVERED_CASE_IDS].sort(),
    )
  })
})

describe('工作流规则：单个原语与 spec 一致', () => {
  it('advanceBlockReason 只给码，且第 6 步恒为 null', () => {
    const testCase = loadCase('eval-step1-no-roster')
    // @case eval-step1-no-roster
    expect(advanceBlockReason(testCase.input.state, 1)).toBe('NO_ROSTER')
    // @case eval-step6-always-null
    expect(advanceBlockReason(loadCase('eval-step6-always-null').input.state, 6)).toBeNull()
  })

  it('furthestReachableStep 与 clampStepToData 各自独立表达「能到哪」与「该停哪」', () => {
    const testCase = loadCase('eval-clamp')
    expect(furthestReachableStep(testCase.input.state)).toBe(6)
    expect(clampStepToData(testCase.input.state)).toBe(2)
  })

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
