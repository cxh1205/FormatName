import { describe, it, expect } from 'vitest'
import { mount } from '@vue/test-utils'
import { createPinia, setActivePinia } from 'pinia'
import { createRouter, createWebHashHistory } from 'vue-router'
import App from '../App.vue'

// 模拟步骤页面组件
const StubComponent = { template: '<div>Stub</div>' }

function createMockRouter() {
  return createRouter({
    history: createWebHashHistory(),
    routes: [
      { path: '/', redirect: '/step1' },
      { path: '/step1', component: StubComponent },
      { path: '/step2', component: StubComponent },
      { path: '/step3', component: StubComponent },
      { path: '/step4', component: StubComponent },
      { path: '/step5', component: StubComponent },
    ],
  })
}

describe('App', () => {
  it('挂载渲染正常', async () => {
    setActivePinia(createPinia())
    const router = createMockRouter()
    router.push('/step1')
    await router.isReady()

    const wrapper = mount(App, {
      global: {
        plugins: [createPinia(), router],
        stubs: { Sidebar: true },
      },
    })
    // 页面应正常挂载
    expect(wrapper.find('.app-shell').exists()).toBe(true)
  })
})
