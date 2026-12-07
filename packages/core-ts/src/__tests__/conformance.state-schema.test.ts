/**
 * 状态结构 / 净化 / 迁移一致性测试。
 *
 * 夹具：spec/conformance/state-schema.json（16 个 case）。
 * 契约：spec/state-schema.md。
 *
 * 逐 case 全量比对净化结果（非法输入的 expected 为 null），断言处用 `// @case <id>` 标注，
 * 供 scripts/check-parity.mjs 收集 case 覆盖情况。
 */

import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { bumpRevision, migrateState, sanitizeState } from '../persistence'
import type { WorkflowState } from '../types'

/** 夹具里的一条 case。 */
interface ConformanceCase {
  id: string
  note?: string
  input: {
    /** 故意给非法输入：可能是任意值，也可能是缺字段的状态。 */
    state: unknown
  }
  expected: WorkflowState | null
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
      new URL('../../../../spec/conformance/state-schema.json', moduleUrl),
    ),
    'utf8',
  ),
) as { area: string; cases: ConformanceCase[] }

/** 本文件断言覆盖的 case id（与下面的 `it` 一一对应）。 */
const COVERED_CASE_IDS = [
  'sanitize-ok',
  'sanitize-version-mismatch',
  'sanitize-not-object',
  'sanitize-bad-step',
  'sanitize-roster-row-width',
  'sanitize-roster-source-unknown',
  'sanitize-segments',
  'sanitize-filesource',
  'sanitize-mappings',
  'migrate-v1-to-v2',
  'revision-increment',
  'conflict-detected',
  'sanitize-version-missing-null',
  'sanitize-revision-invalid',
  'sanitize-updated-at-invalid',
  'sanitize-roster-invalid',
] as const

/** 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。 */
function loadCase(id: string): ConformanceCase {
  const found = fixture.cases.find((item) => item.id === id)
  if (!found) throw new Error(`夹具里没有 case：${id}`)
  return found
}

/**
 * 与 spec/conformance/state-schema.json 一一对应的 case id。
 *
 * `scripts/check-parity.mjs` 靠下面的 `// @case` 注释静态统计两端覆盖；
 * 文件末尾的守卫用例保证这份索引与夹具不会漂移。
 */
const CASE_IDS = [
  // @case sanitize-ok
  'sanitize-ok',
  // @case sanitize-version-mismatch
  'sanitize-version-mismatch',
  // @case sanitize-not-object
  'sanitize-not-object',
  // @case sanitize-bad-step
  'sanitize-bad-step',
  // @case sanitize-roster-row-width
  'sanitize-roster-row-width',
  // @case sanitize-roster-source-unknown
  'sanitize-roster-source-unknown',
  // @case sanitize-segments
  'sanitize-segments',
  // @case sanitize-filesource
  'sanitize-filesource',
  // @case sanitize-mappings
  'sanitize-mappings',
  // @case migrate-v1-to-v2
  'migrate-v1-to-v2',
  // @case revision-increment
  'revision-increment',
  // @case conflict-detected
  'conflict-detected',
  // @case sanitize-version-missing-null
  'sanitize-version-missing-null',
  // @case sanitize-revision-invalid
  'sanitize-revision-invalid',
  // @case sanitize-updated-at-invalid
  'sanitize-updated-at-invalid',
  // @case sanitize-roster-invalid
  'sanitize-roster-invalid',
] as const
describe(`状态净化 / 迁移一致性（${fixture.area}）`, () => {
  it('sanitize-ok：v2 合法状态逐字段原样保留', () => {
    const testCase = loadCase('sanitize-ok')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-version-mismatch：版本 99 属未知版本，整份丢弃为 null', () => {
    const testCase = loadCase('sanitize-version-mismatch')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-not-object：输入不是普通对象时返回 null', () => {
    const testCase = loadCase('sanitize-not-object')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-bad-step：step 越界回退为 1', () => {
    const testCase = loadCase('sanitize-bad-step')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-roster-row-width：行宽按表头宽度补齐 / 截断', () => {
    const testCase = loadCase('sanitize-roster-row-width')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-roster-source-unknown：未知 source 回退 clipboard-text', () => {
    const testCase = loadCase('sanitize-roster-source-unknown')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-segments：非法段丢弃，缺 id 时按 kind-原始下标确定性补齐', () => {
    const testCase = loadCase('sanitize-segments')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-filesource：mode 回退、entries 过滤空串、可选键不写', () => {
    const testCase = loadCase('sanitize-filesource')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-mappings：fileName 非空、rowIndex 有限数、customName 非空才保留', () => {
    const testCase = loadCase('sanitize-mappings')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('migrate-v1-to-v2：v1 迁移到 v2，补 revision=0 / updatedAt=""，业务字段原样保留', () => {
    const testCase = loadCase('migrate-v1-to-v2')
    // @case migrate-v1-to-v2
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('revision-increment：净化不改写 revision 与 updatedAt', () => {
    const testCase = loadCase('revision-increment')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('conflict-detected：净化保留磁盘上的 revision（9），不得改小', () => {
    const testCase = loadCase('conflict-detected')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-version-missing-null：缺 version 字段按未知版本丢弃为 null', () => {
    const testCase = loadCase('sanitize-version-missing-null')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-revision-invalid：revision 非法回退 0，updatedAt 非字符串回退空串', () => {
    const testCase = loadCase('sanitize-revision-invalid')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-updated-at-invalid：updatedAt 形状不合法回退空串', () => {
    const testCase = loadCase('sanitize-updated-at-invalid')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('sanitize-roster-invalid：花名册非法时整份丢弃为 null（不是回退成空表）', () => {
    const testCase = loadCase('sanitize-roster-invalid')
    expect(sanitizeState(testCase.input.state)).toEqual(testCase.expected)
  })

  it('夹具里的每个 case 都有对应断言', () => {
    expect([...fixture.cases.map((item) => item.id)].sort()).toEqual(
      [...COVERED_CASE_IDS].sort(),
    )
  })
})

describe('状态净化的白盒补充', () => {
  it('未知版本（0 / 3 / 字符串 "2"）一律返回 null，不得当作 v1 迁移', () => {
    expect(sanitizeState({ version: 0, step: 2 })).toBeNull()
    expect(sanitizeState({ version: 3, step: 2 })).toBeNull()
    expect(sanitizeState({ version: '2', step: 2 })).toBeNull()
    expect(sanitizeState({ step: 2 })).toBeNull()
  })

  it('数组不是普通对象，返回 null', () => {
    expect(sanitizeState([])).toBeNull()
    expect(sanitizeState(null)).toBeNull()
    expect(sanitizeState(42)).toBeNull()
    expect(sanitizeState('{"step":2}')).toBeNull()
  })

  it('净化不修改入参（结果是新对象）', () => {
    const input = {
      version: 2,
      step: 4,
      roster: { headers: ['姓名'], rows: [['张三']], source: 'csv' },
      formatSegments: [{ kind: 'separator', value: '_' }],
      revision: 3,
      updatedAt: '2026-02-03T04:05:06.000Z',
    }
    const before = JSON.stringify(input)
    const clean = sanitizeState(input)
    expect(JSON.stringify(input)).toBe(before)
    expect(clean).not.toBe(input)
  })

  it('段 id 兜底是确定性的：同一份输入净化两次结果一致', () => {
    const input = {
      version: 2,
      formatSegments: [
        { kind: 'field', value: '姓名' },
        { kind: 'separator', value: '_' },
      ],
    }
    expect(sanitizeState(input)).toEqual(sanitizeState(input))
  })

  it('migrateState 是纯函数：返回新对象、保留未知键、不改写入参', () => {
    const v1 = { version: 1, step: 3, unknownKey: '保留' }
    const before = JSON.stringify(v1)
    const migrated = migrateState(v1)
    expect(migrated).not.toBeNull()
    expect(JSON.stringify(v1)).toBe(before)
    expect(migrated).toMatchObject({
      version: 2,
      step: 3,
      unknownKey: '保留',
      revision: 0,
      updatedAt: '',
    })
  })

  it('migrateState 只负责 v1 → v2，其它版本返回 null', () => {
    expect(migrateState({ version: 2 })).toBeNull()
    expect(migrateState({ version: 99 })).toBeNull()
    expect(migrateState(null)).toBeNull()
  })

  it('migrateState 保留已有的 revision / updatedAt 原值（合法性交给净化层）', () => {
    const migrated = migrateState({ version: 1, revision: 5, updatedAt: '2026-02-03T04:05:06Z' })
    expect(migrated).toMatchObject({ revision: 5, updatedAt: '2026-02-03T04:05:06Z' })
  })

  it('bumpRevision 是纯函数：revision + 1 并写入 updatedAt', () => {
    const state = sanitizeState({
      version: 2,
      step: 2,
      revision: 7,
      updatedAt: '2026-02-03T04:05:06.000Z',
    }) as WorkflowState
    const next = bumpRevision(state, '2026-02-04T00:00:00.000Z')
    expect(next.revision).toBe(8)
    expect(next.updatedAt).toBe('2026-02-04T00:00:00.000Z')
    expect(next.step).toBe(state.step)
    expect(state.revision).toBe(7)
  })

  it('case id 索引与夹具一致', () => {
    const fixtureIds = fixture.cases.map((item) => item.id)
    expect([...CASE_IDS]).toEqual(fixtureIds)
  })
})
