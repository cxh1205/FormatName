import { computed } from 'vue'
import { useStorage } from '@vueuse/core'
import { detectOS, type OSKind } from '../lib/platform'
import { defaultShellFor, isShellKind, type ShellKind } from '../lib/shell'

/** 用户上次选择的 shell，跨会话记住。 */
const stored = useStorage<string>('formatname.shell', defaultShellFor(detectOS()))

/**
 * 命令格式选择。
 *
 * 默认只展示当前系统的默认 shell；用户从尾随菜单里选了别的，就把它
 * 追加到 tablist 里（系统默认按钮始终在最左），并持久化选择。
 */
export function useShell() {
  const systemOS = computed<OSKind>(() => detectOS())
  const systemShell = computed<ShellKind>(() => defaultShellFor(systemOS.value))

  const active = computed<ShellKind>(() =>
    isShellKind(stored.value) ? stored.value : systemShell.value,
  )

  /** tablist 里要显示的顺序：系统默认在前，额外选择在后。 */
  const visible = computed<ShellKind[]>(() => {
    const list: ShellKind[] = [systemShell.value]
    if (active.value !== systemShell.value) list.push(active.value)
    return list
  })

  function select(kind: ShellKind): void {
    if (isShellKind(kind)) stored.value = kind
  }

  return { systemOS, systemShell, active, visible, select }
}
