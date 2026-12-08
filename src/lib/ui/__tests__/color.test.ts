import { describe, expect, it } from 'vitest'
import { contrastText, hexToRgb, normalizeHex, relativeLuminance } from '../color'

describe('棰滆壊宸ュ叿', () => {
  it('褰掍竴鍖栦笁浣嶄笌鍏綅鍗佸叚杩涘埗', () => {
    expect(normalizeHex('#abc')).toBe('#aabbcc')
    expect(normalizeHex('#7C5CFF')).toBe('#7c5cff')
    expect(normalizeHex(' #7c5cff ')).toBe('#7c5cff')
  })

  it('鎷掔粷闈炴硶杈撳叆', () => {
    expect(normalizeHex('7c5cff')).toBeNull()
    expect(normalizeHex('#12345')).toBeNull()
    expect(normalizeHex('purple')).toBeNull()
  })

  it('鎶?hex 瑙ｆ瀽涓?RGB', () => {
    expect(hexToRgb('#7c5cff')).toEqual({ r: 124, g: 92, b: 255 })
    expect(hexToRgb('nope')).toBeNull()
  })

  it('鎸変寒搴﹂€夋嫨涓昏壊涓婄殑鏂囧瓧棰滆壊', () => {
    expect(relativeLuminance('#ffffff')).toBeCloseTo(1, 5)
    expect(contrastText('#7c5cff')).toBe('#ffffff')
    expect(contrastText('#ffe066')).toBe('#14141c')
  })
})
