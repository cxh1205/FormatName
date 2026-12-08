import { computed, watch } from 'vue'
import { useColorMode, useStorage } from '@vueuse/core'
import { contrastText, normalizeHex } from '../lib/ui/color'

/** 主题模式。auto 跟随系统。 */
export type ThemeMode = 'auto' | 'light' | 'dark'

export interface AccentPreset {
  id: string
  label: string
  value: string
}

/** 可选主色。默认紫色，第一项即默认值。 */
export const ACCENT_PRESETS: readonly AccentPreset[] = [
  { id: 'violet', label: '紫罗兰', value: '#7c5cff' },
  { id: 'blue', label: '海蓝', value: '#3b82f6' },
  { id: 'teal', label: '青碧', value: '#14b8a6' },
  { id: 'green', label: '松绿', value: '#12a150' },
  { id: 'amber', label: '琥珀', value: '#e8890c' },
  { id: 'rose', label: '玫红', value: '#e8508a' },
]

/** 默认主色。tokens.css 中的 --accent 与之保持一致。 */
export const DEFAULT_ACCENT = ACCENT_PRESETS[0].value

const accent = useStorage<string>('formatname.accent', DEFAULT_ACCENT)

const colorMode = useColorMode({
  selector: 'html',
  attribute: 'class',
  // light 模式不加类名，dark 模式加 .dark，与 tokens.css 的覆盖方式对齐
  modes: { light: '', dark: 'dark' },
  initialValue: 'auto',
  storageKey: 'formatname.color-mode',
  disableTransition: false,
})

/** 用户选择的模式（含 auto）。 */
const mode = colorMode.store

/** 实际生效的亮暗模式。 */
const resolvedMode = colorMode.state

function applyAccent(value: string): void {
  if (typeof document === 'undefined') return
  const normalized = normalizeHex(value) ?? DEFAULT_ACCENT
  const root = document.documentElement
  root.style.setProperty('--accent', normalized)
  root.style.setProperty('--accent-contrast', contrastText(normalized))
}

watch(accent, applyAccent, { immediate: true })

/**
 * 主题：主色 + 亮暗模式。
 * 状态是模块级的，任何组件调用都拿到同一份，无需 Pinia。
 */
export function useTheme() {
  function setMode(next: ThemeMode): void {
    mode.value = next
  }

  function setAccent(value: string): void {
    accent.value = normalizeHex(value) ?? DEFAULT_ACCENT
  }

  function resetAccent(): void {
    accent.value = DEFAULT_ACCENT
  }

  /** 只在亮/暗之间切换；当前是 auto 时切到系统模式的反面，保证点击有反馈。 */
  function toggleMode(): void {
    mode.value = resolvedMode.value === 'dark' ? 'light' : 'dark'
  }

  return {
    accent: computed(() => accent.value),
    mode: computed(() => mode.value as ThemeMode),
    resolvedMode: computed(() => resolvedMode.value),
    presets: ACCENT_PRESETS,
    setMode,
    setAccent,
    resetAccent,
    toggleMode,
  }
}
