import { beforeEach, describe, expect, it } from 'vitest'
import { nextTick } from 'vue'
import { mount } from '@vue/test-utils'
import Step1Roster from '../steps/Step1Roster.vue'
import { resetWorkflow, useWorkflow } from '../../composables/useWorkflow'

const rows = Array.from({ length: 15 }, (_, index) => [`学生${index + 1}`, String(index + 1)])

beforeEach(async () => {
  await resetWorkflow()
})

describe('Step1Roster', () => {
  it('展示花名册全部行，而不是只截取前几行', async () => {
    const flow = useWorkflow()
    await flow.applyRoster({ headers: ['姓名', '学号'], rows, source: 'csv' })

    const wrapper = mount(Step1Roster)
    await nextTick()

    expect(wrapper.findAll('.preview-table tbody tr')).toHaveLength(15)
    expect(wrapper.text()).toContain('共 15 行')
    expect(wrapper.text()).not.toContain('预览前')
  })

  it('含非法文件名字符的单元格与表头标红并带原因', async () => {
    const flow = useWorkflow()
    await flow.applyRoster({ headers: ['姓名'], rows: [['张/三']], source: 'csv' })

    const wrapper = mount(Step1Roster)
    await nextTick()

    const cell = wrapper.find('td.invalid')
    expect(cell.exists()).toBe(true)
    expect(cell.text()).toBe('张/三')
    expect(cell.attributes('title')).toContain('文件名不支持')

    const header = wrapper.find('th.invalid')
    expect(header.exists()).toBe(true)
    expect(header.attributes('title')).toContain('1 个单元格')
  })
})
