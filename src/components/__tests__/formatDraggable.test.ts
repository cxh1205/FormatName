import { describe, expect, it } from 'vitest'
import { mount } from '@vue/test-utils'
import { VueDraggable } from 'vue-draggable-plus'
import FormatDraggable from '../FormatDraggable.vue'
import type { FormatSegment } from '../../engine/contract'

const segments: FormatSegment[] = [
  { id: 'f1', kind: 'field', value: '姓名' },
  { id: 's1', kind: 'separator', value: '-' },
]

describe('FormatDraggable', () => {
  it('使用 fallback 拖拽模式（Windows WebView2 必需），并保留 180ms 避让', () => {
    const wrapper = mount(FormatDraggable, { props: { segments } })
    const draggable = wrapper.findComponent(VueDraggable)

    expect(draggable.exists()).toBe(true)
    expect(draggable.props('forceFallback')).toBe(true)
    expect(draggable.props('fallbackOnBody')).toBe(true)
    expect(draggable.props('animation')).toBe(180)
  })

  it('渲染字段与分隔符，并给出移除事件', async () => {
    const wrapper = mount(FormatDraggable, { props: { segments } })

    expect(wrapper.findAll('.segment')).toHaveLength(2)
    expect(wrapper.find('.segment-field').text()).toBe('姓名')

    await wrapper.findAll('.segment-remove')[0].trigger('click')
    expect(wrapper.emitted('remove')).toEqual([['f1']])
  })
})
