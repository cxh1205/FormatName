/**
 * 界面用的文本小工具。
 *
 * 都是**展示**用的格式化与排序，规则本身住在 `packages/core-ts` / `crates/core`；
 * 这里只做转出，组件不直接依赖 `@formatname/core-ts`。
 */

export { formatRate } from '@formatname/core-ts/keywords'
export { normalizeForMatch, rowLabel } from '@formatname/core-ts/matching'
export { naturalCompare, naturalSortBy } from '@formatname/core-ts/naturalSort'
export { formatBytes } from '@formatname/core-ts/fileList'
export { SEPARATOR_PRESETS, newSegmentId } from '@formatname/core-ts/naming'

/**
 * 移动数组里的元素（调整优先级用）。
 *
 * 纯数组操作，不涉及规则，因此放在界面工具里。
 */
export function moveItem<T>(items: readonly T[], from: number, to: number): T[] {
  const next = [...items]
  if (from < 0 || from >= next.length || to < 0 || to >= next.length || from === to) return next
  const [moved] = next.splice(from, 1)
  next.splice(to, 0, moved)
  return next
}
