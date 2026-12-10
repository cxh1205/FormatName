import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { overlayCount, registerOverlay, resetBackOverlay } from '../useBackOverlay'

/** 等一次 popstate：jsdom 的历史遍历是异步的。 */
function nextPopState(): Promise<void> {
  return new Promise((resolve) => {
    window.addEventListener('popstate', () => resolve(), { once: true })
  })
}

/** 基准条目的标记：靠 `history.state` 判断自己站在哪一条历史上。 */
const BASE = { marker: 'base' }

/** 浮层压入历史时写入的状态。 */
const TRAP = { formatnameOverlay: true }

beforeEach(() => {
  resetBackOverlay()
  window.history.replaceState(BASE, '')
})

afterEach(() => {
  resetBackOverlay()
})

describe('返回键与浮层', () => {
  it('浮层打开时压一条历史条目', () => {
    const before = window.history.length
    const release = registerOverlay(() => {})

    expect(window.history.length).toBe(before + 1)
    expect(window.history.state).toEqual(TRAP)
    expect(overlayCount.value).toBe(1)

    release()
  })

  it('返回键先收起浮层，而不是把用户带出页面', async () => {
    let closed = 0
    registerOverlay(() => {
      closed += 1
    })
    expect(overlayCount.value).toBe(1)

    const popped = nextPopState()
    window.history.back()
    await popped

    expect(closed).toBe(1)
    expect(overlayCount.value).toBe(0)
    // 退回的是基准条目：既没有多退，也没有把用户带出页面
    expect(window.history.state).toEqual(BASE)
  })

  it('浮层自己关闭时把压入的历史条目还回去', async () => {
    const release = registerOverlay(() => {})
    expect(window.history.state).toEqual(TRAP)

    const popped = nextPopState()
    release()
    await popped

    expect(overlayCount.value).toBe(0)
    expect(window.history.state).toEqual(BASE)
  })

  it('多个浮层时先收起最后打开的那个', async () => {
    const closed: string[] = []
    registerOverlay(() => closed.push('first'))
    registerOverlay(() => closed.push('second'))
    expect(overlayCount.value).toBe(2)

    const popped = nextPopState()
    window.history.back()
    await popped

    expect(closed).toEqual(['second'])
    expect(overlayCount.value).toBe(1)
  })

  it('没有浮层时不拦截返回键', async () => {
    window.history.pushState({ marker: 'probe' }, '')
    expect(window.history.state).toEqual({ marker: 'probe' })

    const popped = nextPopState()
    window.history.back()
    await popped

    // 返回键原样交给浏览器：既没有关掉什么，也没有吞掉这次事件
    expect(overlayCount.value).toBe(0)
    expect(window.history.state).toEqual(BASE)
  })

  it('注销函数可以重复调用，不会把历史多退一次', async () => {
    const release = registerOverlay(() => {})

    const popped = nextPopState()
    release()
    await popped
    expect(window.history.state).toEqual(BASE)

    // 第二次注销时浮层已经不在栈里，什么都不该发生
    release()
    expect(overlayCount.value).toBe(0)
    expect(window.history.state).toEqual(BASE)
  })
})
