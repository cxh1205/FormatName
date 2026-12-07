//! 第 4 步的文件名列表解析（规范见 spec/file-list.md §2、§3）。
//!
//! Web 端拿不到目录，只能让用户粘贴文件名列表。粘贴内容可能带路径、
//! 可能有空行、可能重复，这里统一清洗成「不含路径的文件名数组」。
//!
//! 与 `packages/core-ts/src/fileList.ts` 同构。

use std::collections::HashSet;

use crate::text::trim_whitespace;

/// 按换行符切分文本。
///
/// 换行符 = `U+000A`（LF）或 `U+000D`（CR）；`CRLF` 视作**一个**换行符。
/// 末尾的空段也算一行（`"a\n"` → `["a", ""]`）。
fn split_lines(text: &str) -> Vec<&str> {
    let bytes = text.as_bytes();
    let mut lines: Vec<&str> = Vec::new();
    let mut start = 0usize;
    let mut index = 0usize;

    while index < bytes.len() {
        match bytes[index] {
            b'\r' => {
                lines.push(&text[start..index]);
                index += 1;
                if index < bytes.len() && bytes[index] == b'\n' {
                    index += 1;
                }
                start = index;
            }
            b'\n' => {
                lines.push(&text[start..index]);
                index += 1;
                start = index;
            }
            _ => index += 1,
        }
    }

    lines.push(&text[start..]);
    lines
}

/// 从一行文本里取文件名：去掉目录部分与首尾空白。
///
/// `/` 与 `\` 都算路径分隔符，不区分 Windows / POSIX。
pub fn basename_of(line: &str) -> String {
    let trimmed = trim_whitespace(line);
    if trimmed.is_empty() {
        return String::new();
    }
    let last = trimmed.rsplit(['/', '\\']).next().unwrap_or("");
    trim_whitespace(last).to_string()
}

/// 解析粘贴的文件名列表：
///
/// - 按行拆分（LF / CR / CRLF 都算换行）；
/// - 去掉空行与首尾空白；
/// - 带路径的行只保留文件名；
/// - 重复文件名只保留第一次出现（精确比较，区分大小写）。
pub fn parse_file_list(text: &str) -> Vec<String> {
    let mut seen: HashSet<String> = HashSet::new();
    let mut files: Vec<String> = Vec::new();

    for line in split_lines(text) {
        let name = basename_of(line);
        if name.is_empty() || seen.contains(&name) {
            continue;
        }
        seen.insert(name.clone());
        files.push(name);
    }

    files
}

/// 取扩展名（含点，小写）。没有扩展名时返回空串。
///
/// `dot <= 0` 视为没有扩展名：点在开头（`.gitignore`）或根本没有点。
pub fn extension_of(file_name: &str) -> String {
    match file_name.rfind('.') {
        Some(index) if index > 0 => file_name[index..].to_lowercase(),
        _ => String::new(),
    }
}

/// 去掉扩展名，只留主名。基于 [`extension_of`] 实现。
pub fn strip_extension(file_name: &str) -> String {
    let extension = extension_of(file_name);
    if extension.is_empty() {
        return file_name.to_string();
    }
    drop_tail_code_units(file_name, extension.encode_utf16().count())
}

/// 去掉字符串末尾的若干个 UTF-16 码元（与 JavaScript 的 `slice(0, len - n)` 一致）。
///
/// 切分点落在代理对中间时保留整个码点（Rust 字符串必须是合法 UTF-8）。
fn drop_tail_code_units(value: &str, units: usize) -> String {
    let total: usize = value.chars().map(char::len_utf16).sum();
    let keep = total.saturating_sub(units);

    let mut kept = 0usize;
    let mut out = String::new();
    for ch in value.chars() {
        let next = kept + ch.len_utf16();
        if next > keep {
            break;
        }
        kept = next;
        out.push(ch);
    }
    out
}

/// 人类可读的文件大小。拿不到大小（Web 端粘贴）时返回空串。
///
/// `None` 对应实现里的 `undefined`；`NaN` 同样返回空串。
pub fn format_bytes(bytes: Option<f64>) -> String {
    let Some(bytes) = bytes else {
        return String::new();
    };
    if bytes.is_nan() {
        return String::new();
    }
    if bytes < 1024.0 {
        return format!("{} B", bytes);
    }
    if bytes < 1024.0 * 1024.0 {
        return format!("{} KB", one_decimal(bytes / 1024.0));
    }
    format!("{} MB", one_decimal(bytes / (1024.0 * 1024.0)))
}

/// 保留一位小数，取整规则与 ECMAScript `Number.prototype.toFixed(1)` 一致：
/// 四舍五入，恰好落在 `0.05` 边界时取较大值。
fn one_decimal(value: f64) -> String {
    let negative = value < 0.0;
    let magnitude = value.abs();

    // 先按绝对值取整（与 ECMAScript 相同：符号单独处理）。
    let scaled = magnitude * 10.0;
    let floor = scaled.floor();
    let rounded = if scaled - floor >= 0.5 {
        floor + 1.0
    } else {
        floor
    };

    let units = rounded as u64;
    let sign = if negative { "-" } else { "" };
    format!("{}{}.{}", sign, units / 10, units % 10)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn 换行符包含单独的_cr() {
        assert_eq!(split_lines("a\rb"), vec!["a", "b"]);
        assert_eq!(split_lines("a\r\nb"), vec!["a", "b"]);
        assert_eq!(split_lines("a\n"), vec!["a", ""]);
    }

    #[test]
    fn 文件名剥离路径() {
        assert_eq!(basename_of("  a/b/c.txt "), "c.txt");
        assert_eq!(basename_of("a\\b\\c.txt"), "c.txt");
        assert_eq!(basename_of("a/b/"), "");
    }

    #[test]
    fn 去重只保留首次出现() {
        let entries = parse_file_list("a.txt\na.txt\nb.txt");
        assert_eq!(entries, vec!["a.txt", "b.txt"]);
    }

    #[test]
    fn 扩展名含点并转小写() {
        assert_eq!(extension_of("张三.DOCX"), ".docx");
        assert_eq!(extension_of(".gitignore"), "");
        assert_eq!(extension_of("README."), ".");
        assert_eq!(extension_of("a.b.c"), ".c");
    }

    #[test]
    fn 去扩展名只去最后一段() {
        assert_eq!(strip_extension("张三.tar.gz"), "张三.tar");
        assert_eq!(strip_extension("README."), "README");
        assert_eq!(strip_extension(".gitignore"), ".gitignore");
    }

    #[test]
    fn 字节格式化() {
        assert_eq!(format_bytes(Some(512.0)), "512 B");
        assert_eq!(format_bytes(Some(2048.0)), "2.0 KB");
        assert_eq!(format_bytes(Some(5_242_880.0)), "5.0 MB");
        assert_eq!(format_bytes(None), "");
        assert_eq!(format_bytes(Some(f64::NAN)), "");
        // 四舍五入到一位小数：1.25 → 1.3（边界取较大值）。
        assert_eq!(format_bytes(Some(1280.0)), "1.3 KB");
    }

    #[test]
    fn 字节格式化与网页端逐字一致() {
        assert_eq!(format_bytes(Some(0.0)), "0 B");
        assert_eq!(format_bytes(Some(-5.0)), "-5 B");
        assert_eq!(format_bytes(Some(1023.0)), "1023 B");
        assert_eq!(format_bytes(Some(1024.0)), "1.0 KB");
        assert_eq!(format_bytes(Some(1536.0)), "1.5 KB");
        assert_eq!(format_bytes(Some(1_048_575.0)), "1024.0 KB");
        assert_eq!(format_bytes(Some(1_048_576.0)), "1.0 MB");
        assert_eq!(format_bytes(Some(1_536_000.0)), "1.5 MB");
    }

    #[test]
    fn 去扩展名与网页端逐字一致() {
        // 大写扩展名转小写后长度不变，主名原样保留。
        assert_eq!(strip_extension("张三.DOCX"), "张三");
        assert_eq!(strip_extension("张.三"), "张");
        // 扩展名小写后长度变化时按 UTF-16 码元截断（与 JS 的 slice 一致）。
        assert_eq!(strip_extension("a.İ"), "");
    }
}
