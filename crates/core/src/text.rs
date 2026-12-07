//! 跨语言共享的文本工具（与 `packages/core-ts/src/text.ts` 同构）。
//!
//! 空白集、ASCII 大小写折叠、码点比较在三处复用：
//! 花名册清洗（roster）、文件列表解析（file_list）、自然排序（natural_sort）。
//! 两端必须逐字一致，写在这里便于对照。

/// 空白集（显式枚举，两端一致）。
///
/// **不要**用 `char::is_whitespace`：它多含 `U+0085`，且不含 `U+FEFF`，两端会漂移。
pub const WHITESPACE_CHARS: &str = "\u{0009}\u{000A}\u{000B}\u{000C}\u{000D}\u{0020}\u{00A0}\u{1680}\u{2000}\u{2001}\u{2002}\u{2003}\u{2004}\u{2005}\u{2006}\u{2007}\u{2008}\u{2009}\u{200A}\u{2028}\u{2029}\u{202F}\u{205F}\u{3000}\u{FEFF}";

/// 判断一个字符是否属于空白集。
pub fn is_whitespace(ch: char) -> bool {
    WHITESPACE_CHARS.contains(ch)
}

/// 按空白集去掉首尾空白（不折叠中间的空白）。
pub fn trim_whitespace(value: &str) -> &str {
    value.trim_matches(is_whitespace)
}

/// ASCII 大小写折叠：A–Z 转成 a–z，其余字符不动。
pub fn fold_ascii_case(value: &str) -> String {
    value
        .chars()
        .map(|ch| {
            if ch.is_ascii_uppercase() {
                ch.to_ascii_lowercase()
            } else {
                ch
            }
        })
        .collect()
}

/// 按 Unicode 码点比较两个字符串（locale 无关）。
pub fn compare_by_code_point(left: &str, right: &str) -> std::cmp::Ordering {
    left.chars().cmp(right.chars())
}

/// 码点个数（不是字节数，也不是 UTF-16 单元数）。
pub fn code_point_len(value: &str) -> usize {
    value.chars().count()
}

/// 取前 `limit` 个码点。
pub fn take_code_points(value: &str, limit: usize) -> String {
    value.chars().take(limit).collect()
}

/// 删除零宽字符（U+200B U+200C U+200D U+FEFF）。
pub fn strip_zero_width(value: &str) -> String {
    value
        .chars()
        .filter(|ch| !matches!(ch, '\u{200B}' | '\u{200C}' | '\u{200D}' | '\u{FEFF}'))
        .collect()
}

/// 不换行空格（U+00A0）转成普通空格。
pub fn replace_nbsp(value: &str) -> String {
    value
        .chars()
        .map(|ch| if ch == '\u{00A0}' { ' ' } else { ch })
        .collect()
}

/// CRLF 与单独的 CR 都转成 LF。
pub fn normalize_newlines(value: &str) -> String {
    let mut out = String::with_capacity(value.len());
    let mut chars = value.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '\r' {
            if chars.peek() == Some(&'\n') {
                chars.next();
            }
            out.push('\n');
        } else {
            out.push(ch);
        }
    }
    out
}

/// 单元格清洗：删除零宽字符 → 不换行空格转普通空格 → CRLF/CR 转 LF → 去首尾空白。
pub fn clean_cell(value: &str) -> String {
    trim_whitespace(&normalize_newlines(&replace_nbsp(&strip_zero_width(value)))).to_string()
}
