/**
 * 回归：界面里不允许出现裸码（NO_ROSTER 之类）或未翻译的文案。
 *
 * 曾经的故障：底栏把 `blockReason`（码）直接交给 `t()`，简体中文界面下
 * 显示成「NO_ROSTER」。这里把三种语言都钉住。
 */

import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { mount } from '@vue/test-utils'
import { nextTick } from 'vue'
import App from '../../App.vue'
import { setLocale } from '../../i18n'
import { resetWorkflow } from '../../composables/useWorkflow'

beforeEach(async () => {
  await resetWorkflow()
})

afterEach(() => {
  setLocale('zh-CN')
})

describe('底栏的阻塞原因', () => {
  it('简体中文下显示中文文案，不显示裸码', async () => {
    const wrapper = mount(App)
    await nextTick()

    const chip = wrapper.find('.chip-warning')
    expect(chip.exists()).toBe(true)
    expect(chip.text()).toBe('还没有花名册')
    expect(wrapper.text()).not.toContain('NO_ROSTER')
  })

  it('切到英文 / 繁体中文后跟着变', async () => {
    const wrapper = mount(App)
    await nextTick()

    setLocale('en')
    await nextTick()
    expect(wrapper.find('.chip-warning').text()).toBe('No roster yet')

    setLocale('zh-TW')
    await nextTick()
    expect(wrapper.find('.chip-warning').text()).toBe('還沒有名單')
  })

  it('整页都不出现裸码', async () => {
    const wrapper = mount(App)
    await nextTick()

    const text = wrapper.text()
    for (const code of ['NO_ROSTER', 'NO_KEYWORD', 'NO_FORMAT_FIELD', 'NO_FILES', 'UNMAPPED_FILES']) {
      expect(text).not.toContain(code)
    }
  })
})
