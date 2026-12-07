import { describe, expect, it } from 'vitest'
import {
  advanceBlockReason,
  allFilesMapped,
  canAdvance,
  clampStepToData,
  furthestReachableStep,
  hasFormatField,
  hasRoster,
  nextStepOf,
  resetAfterFileSourceChange,
  resetAfterFormatChange,
  resetAfterKeywordChange,
  resetAfterRosterChange,
  rosterFingerprint,
} from '../workflowRules'
import { STATE_SCHEMA_VERSION, type FileSourceState, type RosterData, type WorkflowState } from '../types'

const roster: RosterData = {
  headers: ['姓名', '学号'],
  rows: [
    ['张三', '01'],
    ['李四', '02'],
  ],
  source: 'csv',
}

function baseState(overrides: Partial<WorkflowState> = {}): WorkflowState {
  return {
    step: 5,
    rosterFingerprint: rosterFingerprint(roster),
    roster,
    selectedKeywords: ['姓名'],
    formatSegments: [{ id: 'f1', kind: 'field', value: '姓名' }],
    fileSource: { mode: 'pasted-list', pastedText: '张三.docx\n李四.docx', entries: ['张三.docx', '李四.docx'] },
    mappings: [
      { fileName: '张三.docx', rowIndex: 0 },
      { fileName: '李四.docx', rowIndex: 1 },
    ],
    version: STATE_SCHEMA_VERSION,
    revision: 0,
    updatedAt: '',
    ...overrides,
  }
}

describe('推进校验', () => {
  it('第 1 步要求有效花名册', () => {
    expect(hasRoster(baseState())).toBe(true)
    expect(advanceBlockReason(baseState(), 1)).toBeNull()
    expect(advanceBlockReason(baseState({ roster: { headers: [], rows: [], source: 'csv' } }), 1)).toBe(
      'NO_ROSTER',
    )
  })

  it('第 2 步要求至少一个关键词', () => {
    expect(advanceBlockReason(baseState({ selectedKeywords: [] }), 2)).toBe('NO_KEYWORD')
    expect(canAdvance(baseState(), 2)).toBe(true)
  })

  it('第 3 步要求格式里至少有一个字段', () => {
    expect(hasFormatField(baseState())).toBe(true)
    expect(
      advanceBlockReason(baseState({ formatSegments: [{ id: 's1', kind: 'separator', value: '-' }] }), 3),
    ).toBe('NO_FORMAT_FIELD')
  })

  it('第 4 步要求文件清单非空，并按平台给出不同提示', () => {
    expect(advanceBlockReason(baseState({ fileSource: { mode: 'folder', entries: [] } }), 4)).toBe(
      'NO_FILES',
    )
    expect(advanceBlockReason(baseState({ fileSource: { mode: 'pasted-list', entries: [] } }), 4)).toBe(
      'NO_FILES',
    )
  })

  it('第 5 步要求所有文件都完成映射', () => {
    expect(allFilesMapped(baseState())).toBe(true)
    expect(canAdvance(baseState({ mappings: [{ fileName: '张三.docx', rowIndex: 0 }] }), 5)).toBe(false)
    expect(advanceBlockReason(baseState({ mappings: [] }), 5)).toBe('UNMAPPED_FILES')
  })

  it('第 6 步没有下一步', () => {
    expect(advanceBlockReason(baseState({ step: 6 }), 6)).toBeNull()
  })

  it('nextStepOf 逐级前进，第 6 步为 null', () => {
    expect(nextStepOf(1)).toBe(2)
    expect(nextStepOf(2)).toBe(3)
    expect(nextStepOf(3)).toBe(4)
    expect(nextStepOf(4)).toBe(5)
    expect(nextStepOf(5)).toBe(6)
    expect(nextStepOf(6)).toBeNull()
  })
})

describe('花名册指纹', () => {
  it('内容相同指纹相同，内容变化指纹不同', () => {
    const b: RosterData = { ...roster, rows: [...roster.rows] }
    const c: RosterData = { ...roster, rows: [['王五', '03']] }
    expect(rosterFingerprint(roster)).toBe(rosterFingerprint(b))
    expect(rosterFingerprint(roster)).not.toBe(rosterFingerprint(c))
  })

  it('同一份数据从不同入口进来不应算换花名册', () => {
    const pasted: RosterData = { ...roster, source: 'clipboard-html' }
    expect(rosterFingerprint(roster)).toBe(rosterFingerprint(pasted))
  })
})

describe('最远可达步骤', () => {
  it('数据完整时可以直达第 6 步', () => {
    expect(furthestReachableStep(baseState({ step: 1 }))).toBe(6)
  })

  it('缺数据时停在缺口前', () => {
    expect(furthestReachableStep(baseState({ step: 1, selectedKeywords: [] }))).toBe(2)
    expect(furthestReachableStep(baseState({ step: 1, formatSegments: [] }))).toBe(3)
    expect(furthestReachableStep(baseState({ step: 1, fileSource: { mode: 'pasted-list', entries: [] } }))).toBe(4)
    expect(furthestReachableStep(baseState({ step: 1, mappings: [] }))).toBe(5)
  })

  it('不会把当前步骤压到可达步骤之下', () => {
    expect(furthestReachableStep(baseState({ step: 6, mappings: [] }))).toBe(6)
  })
})

describe('启动时的步骤钳制', () => {
  it('没有花名册就回第 1 步', () => {
    expect(clampStepToData(baseState({ step: 5, roster: null }))).toBe(1)
    expect(clampStepToData(baseState({ step: 6, roster: { headers: [], rows: [], source: 'csv' } }))).toBe(1)
  })

  it('逐级按数据缺口回退', () => {
    expect(clampStepToData(baseState({ step: 6, selectedKeywords: [] }))).toBe(2)
    expect(clampStepToData(baseState({ step: 6, formatSegments: [] }))).toBe(3)
    expect(clampStepToData(baseState({ step: 6, fileSource: { mode: 'pasted-list', entries: [] } }))).toBe(4)
    expect(clampStepToData(baseState({ step: 6, mappings: [] }))).toBe(5)
  })

  it('数据完整时保持原步骤', () => {
    expect(clampStepToData(baseState({ step: 6 }))).toBe(6)
    expect(clampStepToData(baseState({ step: 1 }))).toBe(1)
  })
})

describe('第 5.3 节递进重置规则', () => {
  it('第 1 步替换花名册：清空第 2–6 步，保留文件清单，步骤落到第 2 步', () => {
    const next = resetAfterRosterChange(baseState(), {
      headers: ['姓名'],
      rows: [['王五']],
      source: 'csv',
    })
    expect(next?.step).toBe(2)
    expect(next?.selectedKeywords).toEqual([])
    expect(next?.formatSegments).toEqual([])
    expect(next?.mappings).toEqual([])
    expect(next?.fileSource.entries).toEqual(['张三.docx', '李四.docx'])
  })

  it('即使用户停在第 1 步，确认新花名册后也落到第 2 步', () => {
    const next = resetAfterRosterChange(baseState({ step: 1 }), {
      headers: ['姓名'],
      rows: [['王五']],
      source: 'csv',
    })
    expect(next?.step).toBe(2)
  })

  it('第 1 步替换成同一份花名册时不做任何清空', () => {
    const state = baseState()
    expect(resetAfterRosterChange(state, state.roster!)).toBeNull()
  })

  it('第 2 步改关键词：清空格式，保留文件清单与映射', () => {
    const next = resetAfterKeywordChange(baseState(), ['学号'])
    expect(next.step).toBe(3)
    expect(next.selectedKeywords).toEqual(['学号'])
    expect(next.formatSegments).toEqual([])
    expect(next.fileSource.entries).toHaveLength(2)
    // 5.3 第 6 条：映射只在花名册替换或文件来源更换时清空
    expect(next.mappings).toHaveLength(2)
  })

  it('第 3 步改格式：第 4 步文件列表与第 5 步映射都保留', () => {
    const next = resetAfterFormatChange(baseState(), [{ id: 'f2', kind: 'field', value: '学号' }])
    expect(next.step).toBe(4)
    expect(next.formatSegments).toEqual([{ id: 'f2', kind: 'field', value: '学号' }])
    expect(next.fileSource.entries).toEqual(['张三.docx', '李四.docx'])
    expect(next.mappings).toHaveLength(2)
  })

  it('第 4 步更换文件来源：清空第 5–6 步，保留关键词与格式', () => {
    const fileSource: FileSourceState = { mode: 'folder', folderPath: 'D:\\作业', entries: ['王五.docx'] }
    const next = resetAfterFileSourceChange(baseState(), fileSource)
    expect(next.step).toBe(5)
    expect(next.mappings).toEqual([])
    expect(next.fileSource.entries).toEqual(['王五.docx'])
    expect(next.selectedKeywords).toEqual(['姓名'])
    expect(next.formatSegments).toHaveLength(1)
  })

  it('从第 6 步更换文件来源会退回第 5 步', () => {
    const fileSource: FileSourceState = { mode: 'pasted-list', entries: ['王五.docx'] }
    expect(resetAfterFileSourceChange(baseState({ step: 6 }), fileSource).step).toBe(5)
  })

  it('用户正停在被改动的步骤时，不把自己弹走（花名册除外）', () => {
    expect(resetAfterKeywordChange(baseState({ step: 2 }), ['学号']).step).toBe(2)
    expect(resetAfterFormatChange(baseState({ step: 3 }), []).step).toBe(3)
    expect(
      resetAfterFileSourceChange(baseState({ step: 4 }), { mode: 'pasted-list', entries: [] }).step,
    ).toBe(4)
  })

  it('回到前面的步骤并替换数据时，后续步骤被退回', () => {
    expect(resetAfterKeywordChange(baseState({ step: 6 }), ['学号']).step).toBe(3)
    expect(resetAfterFormatChange(baseState({ step: 6 }), []).step).toBe(4)
  })
})
