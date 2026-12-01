import { describe, expect, it } from 'vitest'
import { mount } from '@vue/test-utils'
import App from '../../App.vue'

describe('App 外壳', () => {
  it('渲染六个步骤圆点与底部操作栏', () => {
    const wrapper = mount(App)

    expect(wrapper.findAll('.indicator-item')).toHaveLength(6)
    expect(wrapper.text()).toContain('FormatName')
    expect(wrapper.text()).toContain('上一步')

    const next = wrapper.findAll('button').find((button) => button.text().trim() === '下一步')
    expect(next).toBeTruthy()
    // 第 1 步没有花名册，下一步必须禁用
    expect(next?.attributes('disabled')).toBeDefined()
  })
})
