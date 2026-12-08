import { beforeEach, describe, expect, it } from 'vitest'
import { nextTick } from 'vue'
import { flushPromises, mount } from '@vue/test-utils'
import Step5Mapping from '../steps/Step5Mapping.vue'
import { resetWorkflow, useWorkflow } from '../../composables/useWorkflow'

const roster = {
  headers: ['姓名', '学号'],
  rows: [
    ['张三', '01'],
    ['李四', '02'],
  ],
  source: 'csv' as const,
}

beforeEach(async () => {
  await resetWorkflow()
})

describe('Step5Mapping', () => {
  it('默认展示全部文件，待处理置顶且按自然排序', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])
    await flow.setFileSource({
      mode: 'pasted-list',
      entries: ['张三10作业.docx', '张三2作业.docx', '李四.docx'],
      pastedText: '张三10作业.docx\n张三2作业.docx\n李四.docx',
    })

    const wrapper = mount(Step5Mapping)
    await nextTick()
    // onMounted 会自动采用可信匹配：李四.docx 已映射，两个张三文件是重复候选
    await flushPromises()
    await nextTick()

    const names = wrapper.findAll('.old-name').map((node) => node.text())
    expect(names).toEqual(['张三2作业.docx', '张三10作业.docx', '李四.docx'])

    // 默认 tab 是「全部」
    const activeTab = wrapper.find('.tab.active')
    expect(activeTab.text()).toContain('全部')

    // 右侧按「重命名后的名字」展示，方便用户按最终文件名选择
    expect(wrapper.findAll('.student-new').map((node) => node.text())).toEqual(['张三', '李四'])
  })

  it('重名目标自动编号，并在统计与对照中体现', async () => {
    const flow = useWorkflow()
    await flow.applyRoster(roster)
    await flow.setKeywords(['姓名'])
    await flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])
    await flow.setFileSource({
      mode: 'pasted-list',
      entries: ['张三1.docx', '张三2.docx'],
      pastedText: '张三1.docx\n张三2.docx',
    })
    await flow.setMappings([
      { fileName: '张三1.docx', rowIndex: 0 },
      { fileName: '张三2.docx', rowIndex: 0 },
    ])

    const wrapper = mount(Step5Mapping)
    await nextTick()
    await flushPromises()
    await nextTick()

    expect(wrapper.findAll('.new-name').map((node) => node.text())).toEqual([
      '张三.docx',
      '张三(1).docx',
    ])
    expect(wrapper.text()).toContain('自动编号 1')
    expect(wrapper.text()).toContain('重复映射 1 组')
    // 文件状态卡片上也要能看出重名与重复学生
    expect(wrapper.text()).toContain('重名·已编号')
    expect(wrapper.text()).toContain('同一学生重复')
  })
})
