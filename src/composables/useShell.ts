import { computed } from 'vue'
import { useStorage } from '@vueuse/core'
import { detectOS, type OSKind } from '../engine/shared/platform'
import { defaultShellFor, isShellKind, type ShellKind } from '../lib/ui/shell'

/** 当前生效的 shell。 */
const activeStored = useStorage<string>('formatname.shell', defaultShellFor(detectOS()))

/** 用户最近一次选过的非默认 shell。只记一个，切回默认时也不会丢。 */
const lastCustomStored = useStorage<string>('formatname.shell.custom', '')

/**
 * 命令格式选择。
 *
 * 默认只展示当前系统的默认 shell；用户从尾随菜单里选了别的，就把那一项
 * 追加到 tablist 里（系统默认按钮始终在最左），并持久化。
 *
 * 即使之后切回默认 shell，也会**保留最近一次选过的非默认项**，方便一键切回；
 * 但只记这一个，再选新的会覆盖旧的。
 */
export function useShell() {
  const systemOS = computed<OSKind>(() => detectOS())
  const systemShell = computed<ShellKind>(() => defaultShellFor(systemOS.value))

  const active = computed<ShellKind>(() =>
    isShellKind(activeStored.value) ? activeStored.value : systemShell.value,
  )

  /** 最近一次选过的非默认 shell；等于系统默认或从未选过时为 null。 */
  const lastCustom = computed<ShellKind | null>(() => {
    const value = lastCustomStored.value
    if (!isShellKind(value) || value === systemShell.value) return null
    return value
  })

  /** tablist 里要显示的顺序：系统默认在前，额外选择在后（最多两个按钮）。 */
  const visible = computed<ShellKind[]>(() => {
    const list: ShellKind[] = [systemShell.value]
    const extra = active.value !== systemShell.value ? active.value : lastCustom.value
    if (extra !== null && extra !== systemShell.value) list.push(extra)
    return list
  })

  function select(kind: ShellKind): void {
    if (!isShellKind(kind)) return
    activeStored.value = kind
    // 只记住最近一个非默认选项；切回默认时不清空它
    if (kind !== systemShell.value) lastCustomStored.value = kind
  }

  return { systemOS, systemShell, active, lastCustom, visible, select }
}
