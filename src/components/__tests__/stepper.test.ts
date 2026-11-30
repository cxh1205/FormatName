import { describe, expect, it } from 'vitest'
import { mount } from '@vue/test-utils'
import StepIndicator from '../StepIndicator.vue'
import { STEPS } from '../../lib/types'

describe('StepIndicator', () => {
  it('渲染六个步骤圆点', () => {
    const wrapper = mount(StepIndicator, { props: { current: 1 } })
    expect(wrapper.findAll('.indicator-item')).toHaveLength(6)
    expect(wrapper.findAll('.indicator-label').map((node) => node.text())).toEqual(
      STEPS.map((item) => item.title),
    )
  })

  it('只高亮当前步骤', () => {
    const wrapper = mount(StepIndicator, { props: { current: 3 } })
    const active = wrapper.findAll('.indicator-item.active')
    expect(active).toHaveLength(1)
    expect(active[0].text()).toContain('格式')
    expect(active[0].attributes('aria-current')).toBe('step')
  })

  it('已完成的步骤可点击回退，后续步骤禁用', async () => {
    const wrapper = mount(StepIndicator, { props: { current: 3 } })
    const items = wrapper.findAll('.indicator-item')
    expect(items[0].attributes('disabled')).toBeUndefined()
    expect(items[5].attributes('disabled')).toBeDefined()

    await items[0].trigger('click')
    expect(wrapper.emitted('select')).toEqual([[1]])
  })
})
