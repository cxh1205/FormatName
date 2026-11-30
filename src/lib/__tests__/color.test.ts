import { describe, expect, it } from 'vitest'
import { contrastText, hexToRgb, normalizeHex, relativeLuminance } from '../color'

describe('颜色工具', () => {
  it('归一化三位与六位十六进制', () => {
    expect(normalizeHex('#abc')).toBe('#aabbcc')
    expect(normalizeHex('#7C5CFF')).toBe('#7c5cff')
    expect(normalizeHex(' #7c5cff ')).toBe('#7c5cff')
  })

  it('拒绝非法输入', () => {
    expect(normalizeHex('7c5cff')).toBeNull()
    expect(normalizeHex('#12345')).toBeNull()
    expect(normalizeHex('purple')).toBeNull()
  })

  it('把 hex 解析为 RGB', () => {
    expect(hexToRgb('#7c5cff')).toEqual({ r: 124, g: 92, b: 255 })
    expect(hexToRgb('nope')).toBeNull()
  })

  it('按亮度选择主色上的文字颜色', () => {
    expect(relativeLuminance('#ffffff')).toBeCloseTo(1, 5)
    expect(contrastText('#7c5cff')).toBe('#ffffff')
    expect(contrastText('#ffe066')).toBe('#14141c')
  })
})
