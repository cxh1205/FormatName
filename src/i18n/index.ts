/**
 * 轻量 i18n。
 *
 * 以简体中文原文作为 key：组件里写 `t('上传文件')`，简体直接回退到 key，
 * 繁体与英文只需维护一份「中文 → 译文」对照表，避免三份字典各写一遍。
 * 支持 `{name}` 占位符。
 */

import { computed, watch } from 'vue'
import { useStorage } from '@vueuse/core'
import en from './en'
import zhTW from './zh-TW'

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

const dictionaries: Record<Exclude<Locale, 'zh-CN'>, Record<string, string>> = {
  'zh-TW': zhTW,
  en,
}

export const locale = useStorage<Locale>('formatname.locale', 'zh-CN')

function applyHtmlLang(): void {
  if (typeof document !== 'undefined') {
    document.documentElement.lang = locale.value
  }
}

watch(locale, applyHtmlLang, { immediate: true })

export type TranslateParams = Record<string, string | number>

/** 翻译一段中文原文；简体中文直接返回原文。 */
export function t(template: string, params?: TranslateParams): string {
  const dictionary = locale.value === 'zh-CN' ? null : dictionaries[locale.value]
  const text = dictionary?.[template] ?? template
  if (params === undefined) return text
  return text.replace(/\{(\w+)\}/g, (matched, key: string) => {
    const value = params[key]
    return value === undefined ? matched : String(value)
  })
}

export function setLocale(value: Locale): void {
  locale.value = value
  applyHtmlLang()
}

export function currentLocale(): Locale {
  return locale.value
}

/** 组件里用：locale 是响应式的，切换语言会即时重渲染。 */
export function useI18n() {
  return {
    locale: computed(() => locale.value),
    locales: LOCALES,
    t,
    setLocale,
  }
}
