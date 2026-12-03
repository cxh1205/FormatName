import { afterEach, describe, expect, it } from 'vitest'
import { setLocale, t } from '../index'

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
