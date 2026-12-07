/**
 * 花名册指纹。
 *
 * 指纹只用来判断「花名册是否被替换」，不用于安全校验（FNV-1a 32 位可被刻意构造碰撞）。
 *
 * 契约：spec/state-schema.md §7（唯一权威）。
 */

import type { RosterData } from './types'

/** 单元格之间的分隔符：U+001F INFORMATION SEPARATOR ONE。 */
const SEP = '\u001F'

/** 行之间的分隔符：U+001E RECORD SEPARATOR。 */
const REC = '\u001E'

/** FNV-1a 32 位偏移基准。 */
const FNV_OFFSET_BASIS = 0x811c9dc5

/** FNV-1a 32 位质数。 */
const FNV_PRIME = 0x01000193

/**
 * 花名册指纹：`<hex>:<数据行数>`。
 *
 * 载荷 = 表头段与各行段用 U+001F 连接、段与段之间用 U+001E 连接；
 * 哈希是 FNV-1a 32 位，按 **UTF-8 字节**计算（不是 UTF-16 code unit）。
 * `source` 不参与载荷：同一份内容从 CSV 导入还是从剪贴板粘贴，指纹必须相同。
 */
export function rosterFingerprint(roster: RosterData): string {
  const payload = [
    roster.headers.join(SEP),
    ...roster.rows.map((row) => row.join(SEP)),
  ].join(REC)
  const bytes = new TextEncoder().encode(payload)
  let hash = FNV_OFFSET_BASIS
  for (const byte of bytes) {
    hash ^= byte
    hash = Math.imul(hash, FNV_PRIME) >>> 0
  }
  // hex 小写、无前导零填充；后缀是数据行数（不含表头行）。
  return `${hash.toString(16)}:${roster.rows.length}`
}

/** `rosterFingerprint` 的别名，方便按名引用。 */
export const fingerprintOf = rosterFingerprint
