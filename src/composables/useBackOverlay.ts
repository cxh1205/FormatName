/**
 * 返回键与浮层。
 *
 * 安卓返回键最常见的两毛病，这里各治一个：
 *
 * 1. **要按很多次才能退出**：网页每换一步就 `pushState` 一次历史，
 *    用户得把六步的历史一条条退回去才能离开页面。
 *    对策：步骤锚点改用 `replaceState` 写回当前条目（见 `useWorkflow`），
 *    历史里始终只留「进入本页」这一条，返回键一下就退出。
 * 2. **弹窗打开时返回键直接退出页面**：设置、终端引导这类浮层需要先被收起。
 *    对策：浮层打开时压一条历史，返回键先收起浮层；
 *    浮层自己关闭（按钮、点外面）时把那条历史还回去，不留多余条目。
 *
 * 接入方式：组件挂载时 `registerOverlay(close)`，卸载时调用返回的注销函数。
 * 无论浮层是被按钮关掉、点外面关掉，还是被返回键收起，历史都能对上。
 */

import { readonly, ref } from 'vue'

interface OverlayEntry {
  id: number
  /** 收起浮层的回调（通常把组件的可见状态置为 false）。 */
  close: () => void
  /** 自己压入的历史条目是否还在（被返回键消费后置 false）。 */
  trapped: boolean
}

/** 登记中的浮层（后进先出，后打开的先被返回键收起）。 */
const overlays: OverlayEntry[] = []
const count = ref(0)

let nextId = 1
let listening = false
/** 自己调用 `history.back()` 引起的 popstate 要忽略掉。 */
let selfPops = 0

/** 当前登记中的浮层数量（供测试与调试）。 */
export const overlayCount = readonly(count)

function syncCount(): void {
  count.value = overlays.length
}

/** 压一条历史条目：返回键会先落到这里，从而被我们截住。 */
function trap(): void {
  if (typeof window === 'undefined' || typeof window.history?.pushState !== 'function') return
  window.history.pushState({ formatnameOverlay: true }, '')
}

/** 返回键被按下的处理：先收起栈顶浮层，没有浮层就交给浏览器默认行为。 */
function onPopState(): void {
  // 这是我们自己调用 history.back() 造成的，直接忽略。
  if (selfPops > 0) {
    selfPops -= 1
    return
  }
  const top = overlays[overlays.length - 1]
  if (!top) return
  // 浏览器已经退回到上一条历史，浮层压的那条就此消费掉。
  top.trapped = false
  overlays.pop()
  syncCount()
  top.close()
}

function listen(): void {
  if (listening || typeof window === 'undefined') return
  listening = true
  window.addEventListener('popstate', onPopState)
}

/**
 * 登记一个可被返回键收起的浮层。
 *
 * @param close 收起浮层的回调（通常把组件的可见状态置为 false）
 * @returns 注销函数：浮层自己关闭或组件卸载时调用
 */
export function registerOverlay(close: () => void): () => void {
  listen()
  const entry: OverlayEntry = { id: nextId, close, trapped: true }
  nextId += 1
  overlays.push(entry)
  syncCount()
  trap()
  return () => {
    const index = overlays.findIndex((item) => item.id === entry.id)
    // 已经被返回键收走了：历史也已经被浏览器退掉，这里什么都不用做。
    if (index < 0) return
    overlays.splice(index, 1)
    syncCount()
    // 收的不是栈顶：历史条目的顺序已经乱了，先不动，等栈顶收起时一起还。
    if (index !== overlays.length) return
    // 历史条目已被返回键消费，没得还了。
    if (!entry.trapped) return
    entry.trapped = false
    selfPops += 1
    window.history.back()
  }
}

/** 清空登记并摘掉监听（只给测试用）。 */
export function resetBackOverlay(): void {
  overlays.length = 0
  syncCount()
  selfPops = 0
  nextId = 1
  if (listening && typeof window !== 'undefined') {
    window.removeEventListener('popstate', onPopState)
    listening = false
  }
}
