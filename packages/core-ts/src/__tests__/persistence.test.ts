import { describe, expect, it } from 'vitest'
import { isReactive, reactive } from 'vue'
import { sanitizeWorkflowState, snapshotWorkflowState } from '../persistence'
import { STATE_SCHEMA_VERSION, type WorkflowState } from '../types'

function validState(): WorkflowState {
  return {
    step: 4,
    rosterFingerprint: 'csv:abc:3',
    roster: { headers: ['姓名', '学号'], rows: [['张三', '01']], source: 'csv' },
    selectedKeywords: ['姓名'],
    formatSegments: [{ id: 'a', kind: 'field', value: '姓名' }],
    fileSource: { mode: 'pasted-list', pastedText: '张三.docx', entries: ['张三.docx'] },
    mappings: [{ fileName: '张三.docx', rowIndex: 0 }],
    version: STATE_SCHEMA_VERSION,
    revision: 0,
    updatedAt: '',
  }
}

describe('持久化状态净化', () => {
  it('版本不符时返回 null', () => {
    expect(sanitizeWorkflowState({ ...validState(), version: 99 })).toBeNull()
    expect(sanitizeWorkflowState(null)).toBeNull()
    expect(sanitizeWorkflowState('{"step":2}')).toBeNull()
  })

  it('保留合法状态', () => {
    const clean = sanitizeWorkflowState(validState())
    expect(clean).not.toBeNull()
    expect(clean?.step).toBe(4)
    expect(clean?.roster?.rows).toEqual([['张三', '01']])
    expect(clean?.mappings).toHaveLength(1)
  })

  it('补齐行宽到表头宽度，避免按列取值越界', () => {
    const clean = sanitizeWorkflowState({
      ...validState(),
      roster: { headers: ['姓名', '学号', '班级'], rows: [['张三'], ['李四', '02', '三班', '多余']], source: 'csv' },
    })
    expect(clean?.roster?.rows).toEqual([
      ['张三', '', ''],
      ['李四', '02', '三班'],
    ])
  })

  it('非法字段回退到安全默认值', () => {
    const clean = sanitizeWorkflowState({
      version: STATE_SCHEMA_VERSION,
      revision: 0,
      updatedAt: '',
      step: 9,
      selectedKeywords: ['姓名', 42],
      formatSegments: [{ kind: 'field', value: '姓名' }, { kind: 'bogus', value: 'x' }],
      fileSource: { mode: 'weird', entries: ['a.docx', ''] },
      mappings: [{ fileName: '', rowIndex: 0 }, { fileName: 'b.docx', rowIndex: 1, customName: '  ' }],
    })
    expect(clean?.step).toBe(1)
    expect(clean?.selectedKeywords).toEqual([])
    expect(clean?.formatSegments).toHaveLength(1)
    expect(clean?.formatSegments[0].id).toBeTruthy()
    expect(clean?.fileSource.mode).toBe('pasted-list')
    expect(clean?.fileSource.entries).toEqual(['a.docx'])
    expect(clean?.mappings).toHaveLength(1)
    expect(clean?.mappings[0].customName).toBeUndefined()
  })

  it('快照是脱离响应式代理的普通对象', () => {
    const state = reactive(validState())
    const snapshot = snapshotWorkflowState(state)

    expect(isReactive(state)).toBe(true)
    expect(isReactive(snapshot)).toBe(false)
    expect(isReactive(snapshot.formatSegments)).toBe(false)
    expect(snapshot).toEqual(validState())
    expect(snapshot).not.toBe(state)
  })
})
