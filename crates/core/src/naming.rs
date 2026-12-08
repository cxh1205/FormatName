//! 命名生成（规范见 `spec/naming-and-plan.md` §1–§4）。
//!
//! 与 `packages/core-ts/src/naming.ts` 同构，两端必须逐字一致：
//! - 长度一律按 **Unicode 码点** 计（不用 `.len()`，也不用 UTF-16 单元）；
//! - 空白集**显式枚举**（`crate::text::WHITESPACE_CHARS`，25 个码点），
//!   不使用 `char::is_whitespace` / `\s`；
//! - 小写用 Unicode 默认小写映射（`str::to_lowercase()`，等价于 TS 的 `toLowerCase()`）。
//!
//! 纯逻辑：零文件 IO、零平台 API、零文案。

use std::collections::BTreeMap;

use crate::text::{code_point_len, is_whitespace, take_code_points, trim_whitespace};
use crate::types::{FormatSegment, MAX_NAME_CODEPOINTS, RosterData, SegmentKind};

/// 非法字符集（规范 §1）：`\` `/` `:` `*` `?` `"` `<` `>` `|` 与 `U+0000–U+001F`。
///
/// `U+007F`（DEL）**不在**集内，原样保留。
fn is_illegal(ch: char) -> bool {
    matches!(
        ch,
        '\\' | '/' | ':' | '*' | '?' | '"' | '<' | '>' | '|' | '\u{0}'..='\u{1F}'
    )
}

/// 清洗文件名主体：删非法字符 → 空白折叠 → 去首尾的点与空白 → 截断到 120 码点。
///
/// 四步顺序**不可交换**（`U+0009–U+000D` 属控制字符，先被「删除」而不是折叠成空格）。
pub fn sanitize_file_name(name: &str) -> String {
    // 1. 删除非法字符。
    let without_illegal: String = name.chars().filter(|ch| !is_illegal(*ch)).collect();

    // 2. 空白折叠：连续的一串空白 → 单个 `U+0020`。
    let mut collapsed = String::with_capacity(without_illegal.len());
    let mut in_space = false;
    for ch in without_illegal.chars() {
        if is_whitespace(ch) {
            if !in_space {
                collapsed.push(' ');
                in_space = true;
            }
        } else {
            collapsed.push(ch);
            in_space = false;
        }
    }

    // 3. 去首尾的点与空白（中间的点和空白保留）。
    let trimmed = collapsed.trim_matches(|ch| ch == '.' || is_whitespace(ch));

    // 4. 截断到 120 个 Unicode 码点。
    take_code_points(trimmed, MAX_NAME_CODEPOINTS)
}

/// 按格式拼出文件名主体。
///
/// 字段段取「表头 → 取值」表里的值并去掉两端空白；分隔符段**原样保留**。
pub fn build_new_name(segments: &[FormatSegment], values: &BTreeMap<String, String>) -> String {
    let mut joined = String::new();
    for segment in segments {
        match segment.kind {
            SegmentKind::Field => {
                let raw = values.get(&segment.value).map(String::as_str).unwrap_or("");
                joined.push_str(trim_whitespace(raw));
            }
            SegmentKind::Separator => joined.push_str(&segment.value),
        }
    }
    sanitize_file_name(&joined)
}

/// 取原文件名的扩展名（**含点**、**保留原始大小写**）。
///
/// `dot <= 0`（没有 `.`，或 `.` 在开头）时返回空串。
/// 与匹配域的 `extension_of` 不同：匹配域要小写，计划域要保留大小写（规范 §4.3）。
fn extension_preserving_case(file_name: &str) -> String {
    match file_name.rfind('.') {
        Some(0) | None => String::new(),
        Some(dot) => file_name[dot..].to_string(),
    }
}

/// 把主体接回**原文件名**的扩展名。
///
/// `room = max(1, 120 − 扩展名码点数)`，主体按码点截断到 `room`。
pub fn with_extension(base: &str, file_name: &str) -> String {
    let extension = extension_preserving_case(file_name);
    let room = MAX_NAME_CODEPOINTS
        .saturating_sub(code_point_len(&extension))
        .max(1);
    let trimmed = take_code_points(base, room);
    if trimmed.is_empty() {
        String::new()
    } else {
        format!("{trimmed}{extension}")
    }
}

/// 格式里是否至少有一个有效字段。没有字段的格式生成不了名字。
pub fn has_field_segment(segments: &[FormatSegment]) -> bool {
    segments.iter().any(|segment| {
        segment.kind == SegmentKind::Field && !trim_whitespace(&segment.value).is_empty()
    })
}

/// 按表头把一行数据转成「表头 → 取值」表（取值两端空白已去）。
pub fn row_values(headers: &[String], row: &[String]) -> BTreeMap<String, String> {
    let mut values = BTreeMap::new();
    for (index, header) in headers.iter().enumerate() {
        let cell = row.get(index).map(String::as_str).unwrap_or("");
        values.insert(header.clone(), trim_whitespace(cell).to_string());
    }
    values
}

/// 生成段 id：稳定、可复现（两端都用同样的规则）。
///
/// 用「kind + 序号 + 值」的哈希，避免随机数：同一份输入在两端得到同样的段 id，
/// 状态文件才能跨端通用。
fn segment_id(kind: SegmentKind, index: usize, value: &str) -> String {
    let mut hash: u32 = 0x811c_9dc5;
    for byte in kind
        .as_str()
        .as_bytes()
        .iter()
        .chain(index.to_string().as_bytes().iter())
        .chain(value.as_bytes().iter())
    {
        hash ^= u32::from(*byte);
        hash = hash.wrapping_mul(0x0100_0193);
    }
    let prefix = match kind {
        SegmentKind::Field => "field",
        SegmentKind::Separator => "sep",
    };
    format!("{prefix}-{hash:08x}")
}

/// 默认格式：关键字按优先级用下划线连接。
pub fn default_format_segments(keywords: &[String]) -> Vec<FormatSegment> {
    let mut segments = Vec::new();
    for (index, keyword) in keywords.iter().enumerate() {
        if index > 0 {
            segments.push(FormatSegment {
                id: segment_id(SegmentKind::Separator, index, "_"),
                kind: SegmentKind::Separator,
                value: "_".to_string(),
            });
        }
        segments.push(FormatSegment {
            id: segment_id(SegmentKind::Field, index, keyword),
            kind: SegmentKind::Field,
            value: keyword.clone(),
        });
    }
    segments
}

/// 格式的人类可读形式（如「{姓名}_{学号}」），用于预览标题。
pub fn describe_format(segments: &[FormatSegment]) -> String {
    segments
        .iter()
        .map(|segment| match segment.kind {
            SegmentKind::Field => format!("{{{}}}", segment.value),
            SegmentKind::Separator => segment.value.clone(),
        })
        .collect()
}

/// 预览中的一行。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NamePreview {
    pub row_index: usize,
    pub new_name: String,
    /// 这个名字在整份花名册里是否重复。
    pub duplicate: bool,
}

/// 预览结果。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NamePreviews {
    pub rows: Vec<NamePreview>,
    /// 重名组数（基于**全部行**统计，不只统计预览的前几行）。
    pub duplicate_groups: usize,
}

/// 按格式给花名册生成新名字预览。
pub fn build_name_previews(
    roster: &RosterData,
    segments: &[FormatSegment],
    limit: usize,
) -> NamePreviews {
    let names: Vec<String> = roster
        .rows
        .iter()
        .map(|row| build_new_name(segments, &row_values(&roster.headers, row)))
        .collect();

    let mut counts: BTreeMap<&str, usize> = BTreeMap::new();
    for name in &names {
        *counts.entry(name.as_str()).or_insert(0) += 1;
    }

    let rows = names
        .iter()
        .take(limit)
        .enumerate()
        .map(|(row_index, new_name)| NamePreview {
            row_index,
            new_name: new_name.clone(),
            duplicate: counts.get(new_name.as_str()).copied().unwrap_or(0) > 1,
        })
        .collect();

    let duplicate_groups = counts.values().filter(|count| **count > 1).count();

    NamePreviews {
        rows,
        duplicate_groups,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sanitize_deletes_control_chars_instead_of_folding_them() {
        // `U+0009–U+000D` 属控制字符，先被删除而不是折叠成空格。
        assert_eq!(sanitize_file_name("a\tb"), "ab");
        assert_eq!(sanitize_file_name("a\u{0}b"), "ab");
        assert_eq!(sanitize_file_name("a\u{7F}b"), "a\u{7F}b");
    }

    #[test]
    fn sanitize_collapses_whitespace_and_trims_edges() {
        assert_eq!(sanitize_file_name(""), "");
        assert_eq!(sanitize_file_name("   "), "");
        assert_eq!(sanitize_file_name(" . "), "");
        assert_eq!(sanitize_file_name("..a.."), "a");
        assert_eq!(sanitize_file_name("a...b"), "a...b");
    }

    #[test]
    fn sanitize_truncates_by_code_points() {
        let emojis = "😀".repeat(130);
        assert_eq!(sanitize_file_name(&emojis).chars().count(), 120);
        assert_eq!(sanitize_file_name(&"张".repeat(200)).chars().count(), 120);
    }

    #[test]
    fn with_extension_keeps_original_case_and_limits_length() {
        assert_eq!(with_extension("张三", "报告.DOCX"), "张三.DOCX");
        assert_eq!(with_extension("张三", ".gitignore"), "张三");
        assert_eq!(with_extension("", "a.docx"), "");
        // `room = max(1, 120 − 扩展名码点数)`：扩展名超长时主体仍留 1 个码点。
        let long_extension = format!("a.{}", "x".repeat(200));
        let name = with_extension("张三", &long_extension);
        assert_eq!(name.chars().count(), 202);
        assert!(name.starts_with('张'));
    }
}
