import { describe, expect, it } from 'vitest'
import {
  advanceBlockReason,
  allFilesMapped,
  canAdvance,
  hasFormatField,
  hasRoster,
  nextStepOf,
  resetAfterFileSourceChange,
  resetAfterFormatChange,
  resetAfterKeywordChange,
  resetAfterRosterChange,
  rosterFingerprint,
} from '../workflowRules'
import { WORKFLOW_VERSION, type FileSourceState, type WorkflowState } from '../types'

const roster: WorkflowState['roster'] = {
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
    rosterFingerprint: rosterFingerprint(roster!),
    roster,
    selectedKeywords: ['姓名'],
    formatSegments: [{ id: 'f1', kind: 'field', value: '姓名' }],
    fileSource: { mode: 'pasted-list', pastedText: '张三.docx\n李四.docx', entries: ['张三.docx', '李四.docx'] },
    mappings: [
      { fileName: '张三.docx', rowIndex: 0 },
      { fileName: '李四.docx', rowIndex: 1 },
    ],
    version: WORKFLOW_VERSION,
    ...overrides,
  }
}

describe('推进校验', () => {
  it('第 1 步要求有效花名册', () => {
    expect(hasRoster(baseState())).toBe(true)
    expect(advanceBlockReason(baseState(), 1)).toBeNull()
    expect(advanceBlockReason(baseState({ roster: { headers: [], rows: [], source: 'csv' } }), 1)).toBe(
      '请先解析花名册',
    )
  })

  it('第 2 步要求至少一个关键字', () => {
    expect(advanceBlockReason(baseState({ selectedKeywords: [] }), 2)).toBe('至少勾选一个关键字列')
  })

  it('第 3 步要求格式里至少有一个字段', () => {
    expect(hasFormatField(baseState())).toBe(true)
    expect(
      advanceBlockReason(baseState({ formatSegments: [{ id: 's1', kind: 'separator', value: '-' }] }), 3),
    ).toBe('命名格式中至少需要一个字段')
  })

  it('第 4 步要求文件清单非空，并按平台给出不同提示', () => {
    expect(advanceBlockReason(baseState({ fileSource: { mode: 'folder', entries: [] } }), 4)).toBe(
      '请先选择作业文件夹',
    )
    expect(advanceBlockReason(baseState({ fileSource: { mode: 'pasted-list', entries: [] } }), 4)).toBe(
      '请粘贴文件名列表',
    )
  })

  it('第 5 步要求所有文件都完成映射', () => {
    expect(allFilesMapped(baseState())).toBe(true)
    expect(canAdvance(baseState({ mappings: [{ fileName: '张三.docx', rowIndex: 0 }] }), 5)).toBe(false)
    expect(advanceBlockReason(baseState({ mappings: [] }), 5)).toBe('还有文件未映射到学生')
  })

  it('第 6 步没有下一步', () => {
    expect(nextStepOf(6)).toBeNull()
    expect(advanceBlockReason(baseState({ step: 6 }), 6)).toBeNull()
  })
})

describe('花名册指纹', () => {
  it('内容相同指纹相同，内容变化指纹不同', () => {
    const a = baseState().roster!
    const b = { ...a, rows: [...a.rows] }
    const c = { ...a, rows: [['王五', '03']] }
    expect(rosterFingerprint(a)).toBe(rosterFingerprint(b))
    expect(rosterFingerprint(a)).not.toBe(rosterFingerprint(c))
  })
})

describe('第 5.3 节递进重置规则', () => {
  it('第 1 步替换花名册：清空第 2–6 步，保留文件清单', () => {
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

  it('第 1 步替换成同一份花名册时不做任何清空', () => {
    const state = baseState()
    const sameRoster = state.roster!
    expect(resetAfterRosterChange(state, sameRoster)).toBeNull()
  })

  it('第 2 步改关键字：清空第 3–6 步，保留文件清单', () => {
    const next = resetAfterKeywordChange(baseState(), ['学号'])
    expect(next.step).toBe(3)
    expect(next.selectedKeywords).toEqual(['学号'])
    expect(next.formatSegments).toEqual([])
    expect(next.mappings).toEqual([])
    expect(next.fileSource.entries).toHaveLength(2)
  })

  it('第 3 步改格式：清空第 5–6 步，第 4 步文件列表保留', () => {
    const next = resetAfterFormatChange(baseState(), [{ id: 'f2', kind: 'field', value: '学号' }])
    expect(next.step).toBe(4)
    expect(next.formatSegments).toEqual([{ id: 'f2', kind: 'field', value: '学号' }])
    expect(next.mappings).toEqual([])
    expect(next.fileSource.entries).toEqual(['张三.docx', '李四.docx'])
  })

  it('第 4 步更换文件来源：清空第 5–6 步', () => {
    const fileSource: FileSourceState = { mode: 'folder', folderPath: 'D:\\作业', entries: ['王五.docx'] }
    const next = resetAfterFileSourceChange(baseState(), fileSource)
    expect(next.step).toBe(5)
    expect(next.mappings).toEqual([])
    expect(next.fileSource.entries).toEqual(['王五.docx'])
    expect(next.selectedKeywords).toEqual(['姓名'])
    expect(next.formatSegments).toHaveLength(1)
  })

  it('用户正停在被改动的步骤时，不把自己弹走', () => {
    expect(resetAfterKeywordChange(baseState({ step: 2 }), ['学号']).step).toBe(2)
    expect(resetAfterFormatChange(baseState({ step: 3 }), []).step).toBe(3)
    expect(
      resetAfterRosterChange(baseState({ step: 1 }), { headers: ['姓名'], rows: [['王五']], source: 'csv' })?.step,
    ).toBe(1)
  })
})
