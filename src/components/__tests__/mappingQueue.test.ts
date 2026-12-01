import { beforeEach, describe, expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mount } from '@vue/test-utils'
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
    flow.applyRoster(roster)
    flow.setKeywords(['姓名'])
    flow.setFormatSegments([{ id: 'f1', kind: 'field', value: '姓名' }])
    flow.setFileSource({
      mode: 'pasted-list',
      entries: ['张三10作业.docx', '张三2作业.docx', '李四.docx'],
      pastedText: '张三10作业.docx\n张三2作业.docx\n李四.docx',
    })

    const wrapper = mount(Step5Mapping)
    await nextTick()
    // onMounted 会自动采用可信匹配：李四.docx 已映射，两个张三文件是重复候选
    await nextTick()

    const names = wrapper.findAll('.file-name').map((node) => node.text())
    expect(names).toEqual(['张三2作业.docx', '张三10作业.docx', '李四.docx'])

    // 默认 tab 是「全部」
    const activeTab = wrapper.find('.tab.active')
    expect(activeTab.text()).toContain('全部')
  })
})
