import { describe, expect, it } from 'vitest'
import { mount } from '@vue/test-utils'
import StepIndicator from '../StepIndicator.vue'
import { STEPS } from '../../engine/contract'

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
    expect(active[0].text()).toContain('排新格式')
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

  it('前序数据没改过时，可以直接点到最新进度', async () => {
    const wrapper = mount(StepIndicator, { props: { current: 2, reachable: 5 } })
    const items = wrapper.findAll('.indicator-item')

    expect(items[4].classes()).toContain('reachable')
    expect(items[4].classes()).not.toContain('active')
    expect(items[4].attributes('disabled')).toBeUndefined()
    expect(items[5].attributes('disabled')).toBeDefined()
    expect(items[5].classes()).toContain('todo')

    await items[4].trigger('click')
    expect(wrapper.emitted('select')).toEqual([[5]])
  })

  it('回看第 3 步时，已到达的其它步骤保持普通样式，未到达的第 6 步灰色禁用', () => {
    const wrapper = mount(StepIndicator, { props: { current: 3, reachable: 5 } })
    const items = wrapper.findAll('.indicator-item')

    expect(items.map((item) => item.classes())).toEqual([
      expect.arrayContaining(['reachable']),
      expect.arrayContaining(['reachable']),
      expect.arrayContaining(['active']),
      expect.arrayContaining(['reachable']),
      expect.arrayContaining(['reachable']),
      expect.arrayContaining(['todo']),
    ])
    expect(items[0].classes()).not.toContain('active')
    expect(items[5].attributes('disabled')).toBeDefined()
  })
})
