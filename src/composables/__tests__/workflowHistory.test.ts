import { describe, expect, it } from 'vitest'
import type { RosterData } from '../../engine/contract'
import { initializeWorkflow, useWorkflow } from '../useWorkflow'

const roster: RosterData = {
  headers: ['姓名', '学号'],
  rows: [
    ['张三', '01'],
    ['李四', '02'],
  ],
  source: 'csv',
}

describe('步骤锚点与浏览器历史', () => {
  it('换步骤只改写当前条目，不压新历史（安卓返回键一下就能退出）', async () => {
    await initializeWorkflow()
    const flow = useWorkflow()
    const before = window.history.length

    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])
    await flow.setFileSource({
      mode: 'pasted-list',
      entries: ['张三的作业.docx'],
      pastedText: '张三的作业.docx',
    })

    // 锚点照旧跟随当前步骤
    expect(window.location.hash).toBe(`#/step/${flow.state.step}`)
    // 但历史长度不变：返回键一下就能退出页面
    expect(window.history.length).toBe(before)
  })
})
