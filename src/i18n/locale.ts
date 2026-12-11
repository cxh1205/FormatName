/**
 * 语言状态。
 *
 * 单独成文件是为了让 `index.ts`（界面文案）与 `messages.ts`（码表文案）
 * 都能拿到当前语言，而不会互相 import 成环。
 *
 * 语言持久化在 `formatname.locale`，默认简体中文；**不要改键名**（会丢用户设置）。
 */

import { watch } from 'vue'
import { useStorage } from '@vueuse/core'

export type Locale = 'zh-CN' | 'zh-TW' | 'en'

export interface LocaleOption {
  value: Locale
  label: string
}

/** 语言选项用各自的原生写法展示。 */
export const LOCALES: readonly LocaleOption[] = [
  { value: 'zh-CN', label: '简体中文' },
  { value: 'zh-TW', label: '繁體中文' },
  { value: 'en', label: 'English' },
]

export const locale = useStorage<Locale>('formatname.locale', 'zh-CN')

export function applyHtmlLang(): void {
  if (typeof document !== 'undefined') {
    document.documentElement.lang = locale.value
  }
}

watch(locale, applyHtmlLang, { immediate: true })

export function setLocale(value: Locale): void {
  locale.value = value
  applyHtmlLang()
}

export function currentLocale(): Locale {
  return locale.value
}
