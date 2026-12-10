import { afterEach, describe, expect, it } from 'vitest'
import { mount } from '@vue/test-utils'
import { nextTick } from 'vue'
import App from '../../App.vue'
import { overlayCount, resetBackOverlay } from '../../composables/useBackOverlay'

/** 等一次 popstate 与随后的界面刷新（jsdom 的历史遍历是异步的）。 */
async function pressBack(): Promise<void> {
  const popped = new Promise<void>((resolve) => {
    window.addEventListener('popstate', () => resolve(), { once: true })
  })
  window.history.back()
  await popped
  await nextTick()
}

afterEach(() => {
  resetBackOverlay()
})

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

  it('右上角显示的版本号来自构建注入', () => {
    const wrapper = mount(App)
    expect(wrapper.find('.brand-version').text()).toBe(__APP_VERSION__)
    expect(__APP_VERSION__).toMatch(/^\d+\.\d+\.\d+$/)
  })
})

describe('安卓返回键与浮层', () => {
  it('设置面板打开时登记到返回键', async () => {
    const wrapper = mount(App)
    const trigger = wrapper.findAll('button').find((button) => button.text().trim() === '设置')
    await trigger?.trigger('click')

    expect(wrapper.find('[role="dialog"]').exists()).toBe(true)
    expect(overlayCount.value).toBe(1)
  })

  it('返回键先收起设置面板，而不是退出页面', async () => {
    const wrapper = mount(App)
    const trigger = wrapper.findAll('button').find((button) => button.text().trim() === '设置')
    await trigger?.trigger('click')
    expect(wrapper.find('[role="dialog"]').exists()).toBe(true)

    await pressBack()

    expect(wrapper.find('[role="dialog"]').exists()).toBe(false)
    expect(overlayCount.value).toBe(0)
  })

  it('用按钮关闭设置面板时把历史条目还回去', async () => {
    const wrapper = mount(App)
    const trigger = wrapper.findAll('button').find((button) => button.text().trim() === '设置')
    await trigger?.trigger('click')

    const close = wrapper.find('[role="dialog"]').findAll('button').find((button) => button.text().trim() === '✕')
    await close?.trigger('click')

    expect(wrapper.find('[role="dialog"]').exists()).toBe(false)
    expect(overlayCount.value).toBe(0)
  })
})
