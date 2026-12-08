/** 颜色工具：只处理 #rgb / #rrggbb，用作主题色的对比文字与合法性校验。 */

export interface RGB {
  r: number
  g: number
  b: number
}

/** 把 #abc / #aabbcc 归一为 #aabbcc；非法输入返回 null。 */
export function normalizeHex(value: string): string | null {
  const raw = value.trim()
  if (!/^#([0-9a-f]{3}|[0-9a-f]{6})$/i.test(raw)) return null
  const hex = raw.slice(1).toLowerCase()
  if (hex.length === 3) {
    return `#${hex[0]}${hex[0]}${hex[1]}${hex[1]}${hex[2]}${hex[2]}`
  }
  return `#${hex}`
}

/** hex → RGB。非法输入返回 null。 */
export function hexToRgb(value: string): RGB | null {
  const hex = normalizeHex(value)
  if (!hex) return null
  return {
    r: parseInt(hex.slice(1, 3), 16),
    g: parseInt(hex.slice(3, 5), 16),
    b: parseInt(hex.slice(5, 7), 16),
  }
}

/** 相对亮度，用于判断该配白字还是黑字。 */
export function relativeLuminance(value: string): number {
  const rgb = hexToRgb(value)
  if (!rgb) return 0
  const channel = (c: number) => {
    const s = c / 255
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4
  }
  return 0.2126 * channel(rgb.r) + 0.7152 * channel(rgb.g) + 0.0722 * channel(rgb.b)
}

/** 主色上的文字颜色：亮背景配深字，暗背景配白字。 */
export function contrastText(value: string): string {
  return relativeLuminance(value) > 0.55 ? '#14141c' : '#ffffff'
}
