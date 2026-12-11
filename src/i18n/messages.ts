/**
 * 核心码 → 文案映射。
 *
 * 核心（packages/core-ts / crates/core）只返回码，不产出文案；
 * 文案统一放在 spec/messages/{zh-CN,zh-TW,en}.json，这里按当前语言取词并替换占位符。
 */

import { locale, type Locale } from './locale'
import zhCN from '../../spec/messages/zh-CN.json'
import zhTW from '../../spec/messages/zh-TW.json'
import enMessages from '../../spec/messages/en.json'

/** 码表的分段，与 spec/messages/*.json 的结构一致。 */
export type MessageSection = 'block' | 'reason' | 'skip' | 'problem' | 'failure' | 'error'

export type MessageParams = Record<string, string | number>

type MessageTable = Record<MessageSection, Record<string, string>>

/** 段落的固定顺序：跨段查找码时按这个顺序取第一个命中的。 */
const SECTIONS: readonly MessageSection[] = ['block', 'reason', 'skip', 'problem', 'failure', 'error']

const tables: Record<Locale, MessageTable> = {
  'zh-CN': zhCN as unknown as MessageTable,
  'zh-TW': zhTW as unknown as MessageTable,
  en: enMessages as unknown as MessageTable,
}

/** 替换 `{name}` 形式的占位符。 */
export function fillParams(text: string, params?: MessageParams): string {
  if (params === undefined) return text
  return text.replace(/\{(\w+)\}/g, (matched, key: string) => {
    const value = params[key]
    return value === undefined ? matched : String(value)
  })
}

/** 取某个码的文案；找不到时原样返回码本身（不猜文案）。 */
export function messageOf(section: MessageSection, code: string, params?: MessageParams): string {
  const table = tables[locale.value] ?? tables['zh-CN']
  const text = table[section]?.[code] ?? code
  return fillParams(text, params)
}

/**
 * 不指定段落，在所有段落里找一个码的文案；找不到返回 null。
 *
 * 兜底用：界面里如果不小心把「码」直接丢给了 `t()`，至少还能显示成当前语言的文案，
 * 而不是把 `NO_ROSTER` 这种裸码甩给用户。
 */
export function messageOfCode(code: string, params?: MessageParams): string | null {
  const table = tables[locale.value] ?? tables['zh-CN']
  for (const section of SECTIONS) {
    const text = table[section]?.[code]
    if (text !== undefined) return fillParams(text, params)
  }
  return null
}

/** 某个分段里的全部码（用于完整性测试）。 */
export function messageCodes(section: MessageSection): string[] {
  return Object.keys(tables['zh-CN'][section] ?? {})
}

/** 组件里用：locale 是响应式的，切换语言会即时重渲染。 */
export function useMessages() {
  return {
    locale,
    messageOf,
    messageOfCode,
    messageCodes,
  }
}
