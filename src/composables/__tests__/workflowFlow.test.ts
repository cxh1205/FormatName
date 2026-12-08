import { beforeEach, describe, expect, it } from 'vitest'
import { createEmptyWorkflow, saveWorkflowState } from '../../lib/backend'
import { rosterFingerprint } from '../../lib/workflowRules'
import { STATE_SCHEMA_VERSION, type RosterData, type WorkflowState } from '../../lib/types'
import { initializeWorkflow, resetWorkflow, useWorkflow } from '../useWorkflow'

const roster: RosterData = {
  headers: ['姓名', '学号'],
  rows: [
    ['张三', '01'],
    ['李四', '02'],
  ],
  source: 'csv',
}

beforeEach(async () => {
  await resetWorkflow()
})

describe('六步走通', () => {
  it('从空状态一路推进到第 6 步', async () => {
    const flow = useWorkflow()
    expect(flow.state.step).toBe(1)

    await flow.applyRoster(roster)
    expect(flow.state.step).toBe(2)

    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])
    await flow.setFileSource({ mode: 'pasted-list', entries: ['张三的作业.docx'], pastedText: '张三的作业.docx' })
    await flow.setMappings([{ fileName: '张三的作业.docx', rowIndex: 0 }])

    expect(flow.blockReason.value).toBeNull()

    await flow.next()
    expect(flow.state.step).toBe(3)
    await flow.next()
    expect(flow.state.step).toBe(4)
    await flow.next()
    expect(flow.state.step).toBe(5)
    await flow.next()
    expect(flow.state.step).toBe(6)
  })

  it('缺少数据时无法跳过步骤', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    // 没有勾选关键词，第 2 步不放行
    await flow.next()
    expect(flow.state.step).toBe(2)
    expect(flow.blockReason.value).toBe('NO_KEYWORD')
  })

  it('第 3 步改格式保留文件清单与映射', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFileSource({ mode: 'pasted-list', entries: ['张三的作业.docx'] })
    await flow.setMappings([{ fileName: '张三的作业.docx', rowIndex: 0 }])
    await flow.setFormatSegments([{ id: 'f2', kind: 'field', value: '学号' }])

    expect(flow.state.formatSegments[0].value).toBe('学号')
    expect(flow.state.fileSource.entries).toEqual(['张三的作业.docx'])
    expect(flow.state.mappings).toHaveLength(1)
  })

  it('更换文件来源清空映射但保留关键词与格式', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])
    await flow.setFileSource({ mode: 'pasted-list', entries: ['张三的作业.docx'] })
    await flow.setMappings([{ fileName: '张三的作业.docx', rowIndex: 0 }])

    await flow.setFileSource({ mode: 'pasted-list', entries: ['李四.docx'] })

    expect(flow.state.mappings).toEqual([])
    expect(flow.state.selectedKeywords).toEqual(['姓名'])
    expect(flow.state.formatSegments).toHaveLength(1)
  })
})

describe('启动恢复', () => {
  it('恢复上次进度，并把没有数据支撑的步骤钳制回来', async () => {
    const saved: WorkflowState = {
      ...createEmptyWorkflow(),
      step: 6,
      roster,
      rosterFingerprint: rosterFingerprint(roster),
      selectedKeywords: ['姓名'],
      formatSegments: [{ id: 'f1', kind: 'field', value: '姓名' }],
      fileSource: { mode: 'pasted-list', pastedText: '张三的作业.docx', entries: ['张三的作业.docx'] },
      mappings: [],
      version: STATE_SCHEMA_VERSION,
      revision: 0,
      updatedAt: '',
    }
    await saveWorkflowState(saved)

    await initializeWorkflow()
    const flow = useWorkflow()

    // 有文件但没有映射 → 不能停在第 6 步
    expect(flow.state.step).toBe(5)
    expect(flow.state.roster?.rows).toHaveLength(2)
    expect(flow.state.selectedKeywords).toEqual(['姓名'])
    // 启动后 URL 锚点跟随当前步骤
    expect(window.location.hash).toBe('#/step/5')

    await flow.goTo(3)
    expect(window.location.hash).toBe('#/step/3')
    await flow.goTo(5)
    expect(window.location.hash).toBe('#/step/5')
  })
})
