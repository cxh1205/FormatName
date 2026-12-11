/**
 * 轻量 i18n。
 *
 * 以简体中文原文作为 key：组件里写 `t('上传文件')`，简体直接回退到 key，
 * 繁体与英文只需维护一份「中文 → 译文」对照表，避免三份字典各写一遍。
 * 支持 `{name}` 占位符。
 *
 * **码不是文案**：核心返回的是码（`NO_ROSTER` / `CONFLICT_SKIPPED` …），
 * 必须用 `messageOf('block', code)` 之类的码表映射，界面里不允许直接显示裸码。
 * 万一有人把码误传给了 `t()`，这里会兜底回码表，不至于把英文码甩给用户。
 */

import { computed } from 'vue'

import en from './en'
import zhTW from './zh-TW'
import { fillParams, messageOfCode } from './messages'
import {
  LOCALES,
  currentLocale,
  locale,
  setLocale,
  type Locale,
  type LocaleOption,
} from './locale'

export { LOCALES, currentLocale, locale, setLocale }
export type { Locale, LocaleOption }

const dictionaries: Record<Exclude<Locale, 'zh-CN'>, Record<string, string>> = {
  'zh-TW': zhTW,
  en,
}

/** 像「码」的 key：全大写字母、数字与下划线。 */
const CODE_LIKE = /^[A-Z][A-Z0-9_]*$/

export type TranslateParams = Record<string, string | number>

/** 翻译一段中文原文；简体中文直接返回原文。 */
export function t(template: string, params?: TranslateParams): string {
  const dictionary = locale.value === 'zh-CN' ? null : dictionaries[locale.value]
  const direct = dictionary?.[template]
  if (direct !== undefined) return fillParams(direct, params)
  // 码误传给了 t()：退回码表映射，不把裸码甩给用户。
  if (CODE_LIKE.test(template)) {
    const mapped = messageOfCode(template, params)
    if (mapped !== null) return mapped
  }
  return fillParams(template, params)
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

/**
 * 花名册表头的显示文案。
 *
 * 核心在「没有表头 / 表头为空」时会自动生成「第 N 列」这种占位表头，
 * 直接显示在英文界面里就是一串中文，所以显示前统一过一遍。
 * 其它表头是用户自己的数据，原样返回。
 */
export function headerLabel(header: string): string {
  const matched = /^第\s*(\d+)\s*列$/.exec(header)
  if (!matched) return header
  return t('第 {index} 列', { index: matched[1] })
}
