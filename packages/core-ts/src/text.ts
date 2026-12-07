/**
 * 跨语言共享的文本工具。
 *
 * 空白集、ASCII 大小写折叠、码点比较在三处复用：
 * 花名册清洗（roster）、文件列表解析（fileList）、自然排序（naturalSort）。
 * 两端（TypeScript / Rust）必须逐字一致，写在这里便于对照。
 */

/**
 * 空白集（显式枚举，两端一致）。
 * 等价于 JavaScript 的 String.prototype.trim，但写出来是为了让 Rust 端逐字对照。
 */
export const WHITESPACE_CHARS =
  '\u0009\u000A\u000B\u000C\u000D\u0020\u00A0\u1680' +
  '\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A' +
  '\u2028\u2029\u202F\u205F\u3000\uFEFF'

const WHITESPACE_PATTERN = new RegExp(`^[${WHITESPACE_CHARS}]+|[${WHITESPACE_CHARS}]+$`, 'g')

/** 按空白集去掉首尾空白（不折叠中间的空白）。 */
export function trimWhitespace(value: string): string {
  return value.replace(WHITESPACE_PATTERN, '')
}

/** ASCII 大小写折叠：A–Z 转成 a–z，其余字符不动。 */
export function foldAsciiCase(value: string): string {
  let result = ''
  for (const char of value) {
    const code = char.codePointAt(0) ?? 0
    result += code >= 65 && code <= 90 ? String.fromCharCode(code + 32) : char
  }
  return result
}

/** 按 Unicode 码点比较两个字符串（locale 无关）。 */
export function compareByCodePoint(left: string, right: string): number {
  if (left === right) return 0
  const a = [...left]
  const b = [...right]
  const limit = Math.min(a.length, b.length)
  for (let index = 0; index < limit; index += 1) {
    const x = a[index].codePointAt(0) ?? 0
    const y = b[index].codePointAt(0) ?? 0
    if (x !== y) return x < y ? -1 : 1
  }
  return a.length - b.length
}
