import { afterEach, describe, expect, it } from 'vitest'
import { setLocale, t } from '../index'
import { messageOf, messageCodes } from '../messages'
import zhCN from '../../../spec/messages/zh-CN.json'
import zhTW from '../../../spec/messages/zh-TW.json'
import en from '../../../spec/messages/en.json'

afterEach(() => {
  setLocale('zh-CN')
})

describe('i18n', () => {
  it('简体中文直接返回原文并支持占位符', () => {
    expect(t('设置')).toBe('设置')
    expect(t('已被 {count} 个文件占用', { count: 2 })).toBe('已被 2 个文件占用')
  })

  it('可以切换为英文与繁体中文', () => {
    setLocale('en')
    expect(t('设置')).toBe('Settings')
    expect(t('已被 {count} 个文件占用', { count: 2 })).toBe('Used by 2 file(s)')
    expect(document.documentElement.lang).toBe('en')

    setLocale('zh-TW')
    expect(t('改文件名')).toBe('改檔名')
    expect(t('设置')).toBe('設定')
    expect(document.documentElement.lang).toBe('zh-TW')
  })

  it('未知文案回退到中文原文', () => {
    setLocale('en')
    expect(t('这段文案还没有翻译')).toBe('这段文案还没有翻译')
  })
})

describe('码 → 文案', () => {
  it('阻塞码在三种语言下都有文案', () => {
    expect(messageOf('block', 'NO_ROSTER')).toBe('还没有花名册')

    setLocale('en')
    expect(messageOf('block', 'NO_ROSTER')).toBe('No roster yet')

    setLocale('zh-TW')
    expect(messageOf('block', 'NO_ROSTER')).toBe('還沒有名單')
  })

  it('码误传给 t() 时兜底回码表，不把裸码甩给用户', () => {
    expect(t('NO_ROSTER')).toBe('还没有花名册')

    setLocale('en')
    expect(t('NO_ROSTER')).toBe('No roster yet')
    expect(t('CONFLICT_SKIPPED')).toBe('Target name {target} conflicts with another file; skipped')
  })

  it('三份码表的键集合完全一致', () => {
    const sections = Object.keys(zhCN)
    expect(Object.keys(zhTW)).toEqual(sections)
    expect(Object.keys(en)).toEqual(sections)

    for (const section of sections) {
      const codes = Object.keys((zhCN as Record<string, Record<string, string>>)[section])
      expect(Object.keys((zhTW as Record<string, Record<string, string>>)[section])).toEqual(codes)
      expect(Object.keys((en as Record<string, Record<string, string>>)[section])).toEqual(codes)
      for (const code of codes) {
        expect(messageCodes(section as never)).toContain(code)
      }
    }
  })

  it('契约里的每个错误码都有对应文案', () => {
    const codes = ['UNSUPPORTED', 'INVALID_INPUT', 'PARSE_FAILED', 'NOT_FOUND', 'CONFLICT', 'LOCKED', 'IO', 'INTERNAL']
    for (const code of codes) {
      expect(messageOf('error', code)).not.toBe(code)
    }
  })
})
