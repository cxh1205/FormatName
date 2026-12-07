//! 花名册指纹。
//!
//! 指纹只用来判断「花名册是否被替换」，不用于安全校验（FNV-1a 32 位可被刻意构造碰撞）。
//!
//! 契约：spec/state-schema.md §7（唯一权威）。与 `packages/core-ts/src/fingerprint.ts` 同构。

use crate::types::RosterData;

/// 单元格之间的分隔符：U+001F INFORMATION SEPARATOR ONE。
const SEP: char = '\u{1F}';

/// 行之间的分隔符：U+001E RECORD SEPARATOR。
const REC: char = '\u{1E}';

/// FNV-1a 32 位偏移基准。
const FNV_OFFSET_BASIS: u32 = 0x811c_9dc5;

/// FNV-1a 32 位质数。
const FNV_PRIME: u32 = 0x0100_0193;

/// 花名册指纹：`<hex>:<数据行数>`。
///
/// 载荷 = 表头段与各行段用 U+001F 连接、段与段之间用 U+001E 连接；
/// 哈希是 FNV-1a 32 位，按 **UTF-8 字节**计算（不是 UTF-16 code unit）。
/// `source` 不参与载荷：同一份内容从 CSV 导入还是从剪贴板粘贴，指纹必须相同。
pub fn roster_fingerprint(roster: &RosterData) -> String {
    let mut payload = roster.headers.join(&SEP.to_string());
    for row in &roster.rows {
        payload.push(REC);
        payload.push_str(&row.join(&SEP.to_string()));
    }
    let hash = fnv1a_32(payload.as_bytes());
    format!("{:x}:{}", hash, roster.rows.len())
}

/// FNV-1a 32 位哈希（按字节）。
pub fn fnv1a_32(bytes: &[u8]) -> u32 {
    let mut hash = FNV_OFFSET_BASIS;
    for byte in bytes {
        hash ^= u32::from(*byte);
        hash = hash.wrapping_mul(FNV_PRIME);
    }
    hash
}

/// `roster_fingerprint` 的别名，方便按名引用。
pub fn fingerprint_of(roster: &RosterData) -> String {
    roster_fingerprint(roster)
}
