//! 文件名与花名册的匹配（规范见 `spec/matching.md`）。
//!
//! 与 `packages/core-ts/src/matching.ts` 同构，两端必须逐字一致：
//! - 归一化 = Unicode 默认小写 → 删空白集 → 删分隔符集（**固定三步，顺序不可换**）；
//! - 空白集与分隔符集**显式枚举**，不用 `char::is_whitespace`、不用 `\s` 正则；
//! - 命中数优先，其次关键词优先级；并列 → `duplicate`；
//! - 多个文件命中同一行 → 全部降级 `duplicate`。
//!
//! 纯逻辑：零文件 IO、零平台 API、零文案（只返回状态码）。

use std::collections::{HashMap, HashSet};

use crate::naming::{build_new_name, row_values};
use crate::text::is_whitespace;
use crate::types::{FormatSegment, MatchResult, MatchStatus, RosterData};

/// 分隔符集（17 个码点，规范 §3.3 显式枚举）。
///
/// `U+3001` `、`、`U+FF0C` `，`、`U+FF08` `（`、`U+FF09` `）` 是全角逗号与括号，已在集合内。
const SEPARATOR_CHARS: &str =
    "_\u{2D}\u{2013}\u{2014}\u{00B7}.\u{3001},\u{FF0C}(\u{FF08}\u{FF09})[]\u{3010}\u{3011}";

/// 判断一个字符是否属于分隔符集。
fn is_separator(ch: char) -> bool {
    SEPARATOR_CHARS.contains(ch)
}

/// 归一化文本：大小写、空白与常见分隔符都不参与比较。
///
/// 固定三步：① Unicode 默认小写（`str::to_lowercase()`，等价于 TS 的 `toLowerCase()`，
/// 不做 case folding，`ß` 仍是 `ß`，`İ` 会展开成两个码点）；
/// ② 删除空白集（`crate::text::WHITESPACE_CHARS`，25 个码点）中的字符；
/// ③ 删除分隔符集（17 个码点）中的字符。
///
/// **不做** NFKC/NFKD 折叠：全角数字 `２０２４` ≠ 半角 `2024`。
pub fn normalize_for_match(value: &str) -> String {
    value
        .to_lowercase()
        .chars()
        .filter(|ch| !is_whitespace(*ch) && !is_separator(*ch))
        .collect()
}

// 扩展名的取法与去掉规则由 file_list 统一提供（spec/file-list.md §3），
// matching 只复用，不另写一份。
pub use crate::file_list::{extension_of, strip_extension};

/// 判断一个字符串是否全部由 ASCII 数字组成（至少一位）。
fn is_ascii_digits(value: &str) -> bool {
    !value.is_empty() && value.bytes().all(|byte| byte.is_ascii_digit())
}

/// 取值是否出现在文件名里。
///
/// `text` 与 `value` 都必须**已经归一化**。
/// - `value === ''` → `false`（空取值不命中任何文件）。
/// - `value` 全部是 ASCII 数字 → 走**数字边界**规则。
/// - 否则 → 子串包含。
pub fn includes_value(text: &str, value: &str) -> bool {
    if value.is_empty() {
        return false;
    }
    if !is_ascii_digits(value) {
        return text.contains(value);
    }

    // 数字边界：每一次出现都要「左邻不是数字 且 右邻不是数字」才算命中。
    let bytes = text.as_bytes();
    let needle = value.as_bytes();
    let mut from = 0usize;
    while from <= bytes.len() {
        let Some(offset) = text[from..].find(value) else {
            return false;
        };
        let index = from + offset;
        let left_digit = index
            .checked_sub(1)
            .and_then(|pos| bytes.get(pos))
            .is_some_and(|byte| byte.is_ascii_digit());
        let right_digit = bytes
            .get(index + needle.len())
            .is_some_and(|byte| byte.is_ascii_digit());
        if !left_digit && !right_digit {
            return true;
        }
        // 允许重叠：下一次从本次出现之后一个码点继续找。
        from = index + 1;
    }
    false
}

/// 未命中的统一结构。
fn unmatched(file_name: &str) -> MatchResult {
    MatchResult {
        file_name: file_name.to_string(),
        row_index: -1,
        status: MatchStatus::Unmatched,
        candidate_rows: Vec::new(),
        matched_keywords: Vec::new(),
        new_name: None,
    }
}

/// 一行在某个文件下的打分结果。
struct ScoredRow {
    row_index: usize,
    matched_count: usize,
    /// 命中关键词中最小的优先级下标（未命中时为 `None`）。
    first_priority: Option<usize>,
    /// 命中的关键词（列名），按优先级升序。
    matched_keywords: Vec<String>,
}

/// 给每个文件算出一个匹配结果。
///
/// 返回数组与 `entries` **一一对应、同序**（重复文件名也逐个返回）。
pub fn match_files(
    entries: &[String],
    roster: Option<&RosterData>,
    keywords: &[String],
    segments: &[FormatSegment],
) -> Vec<MatchResult> {
    let Some(roster) = roster else {
        return entries.iter().map(|name| unmatched(name)).collect();
    };
    if keywords.is_empty() {
        return entries.iter().map(|name| unmatched(name)).collect();
    }

    // 关键词 → 列下标；花名册里没有的列直接剔除（优先级仍按原下标算，不重新编号）。
    let columns: Vec<(usize, usize)> = keywords
        .iter()
        .enumerate()
        .filter_map(|(priority, keyword)| {
            roster
                .headers
                .iter()
                .position(|header| header == keyword)
                .map(|column| (priority, column))
        })
        .collect();
    if columns.is_empty() {
        return entries.iter().map(|name| unmatched(name)).collect();
    }

    let mut results: Vec<MatchResult> = Vec::with_capacity(entries.len());
    for file_name in entries {
        let normalized = normalize_for_match(&strip_extension(file_name));

        // 逐行打分。
        let scored: Vec<ScoredRow> = roster
            .rows
            .iter()
            .enumerate()
            .map(|(row_index, row)| {
                let mut matched_count = 0usize;
                let mut first_priority: Option<usize> = None;
                let mut matched_keywords: Vec<String> = Vec::new();
                for (priority, column) in &columns {
                    let cell = row.get(*column).map(String::as_str).unwrap_or("");
                    let value = normalize_for_match(cell);
                    if includes_value(&normalized, &value) {
                        matched_count += 1;
                        first_priority = Some(match first_priority {
                            Some(current) => current.min(*priority),
                            None => *priority,
                        });
                        matched_keywords.push(keywords[*priority].clone());
                    }
                }
                ScoredRow {
                    row_index,
                    matched_count,
                    first_priority,
                    matched_keywords,
                }
            })
            .collect();

        // 候选 = 命中数 > 0 的行。
        let positive: Vec<&ScoredRow> = scored
            .iter()
            .filter(|item| item.matched_count > 0)
            .collect();
        if positive.is_empty() {
            results.push(unmatched(file_name));
            continue;
        }

        // 命中数优先，其次关键词优先级。
        let best_count = positive
            .iter()
            .map(|item| item.matched_count)
            .max()
            .unwrap_or_default();
        let by_count: Vec<&ScoredRow> = positive
            .iter()
            .copied()
            .filter(|item| item.matched_count == best_count)
            .collect();
        let best_priority = by_count
            .iter()
            .filter_map(|item| item.first_priority)
            .min()
            .unwrap_or_default();
        let finalists: Vec<&ScoredRow> = by_count
            .iter()
            .copied()
            .filter(|item| item.first_priority == Some(best_priority))
            .collect();

        let first = finalists[0];
        results.push(MatchResult {
            file_name: file_name.clone(),
            row_index: first.row_index as i64,
            status: if finalists.len() == 1 {
                MatchStatus::Matched
            } else {
                MatchStatus::Duplicate
            },
            candidate_rows: finalists.iter().map(|item| item.row_index).collect(),
            matched_keywords: first.matched_keywords.clone(),
            new_name: None,
        });
    }

    // 跨文件冲突：多个文件命中同一行 → 全部降级为 `duplicate`，且不生成新名。
    let mut files_by_row: HashMap<i64, usize> = HashMap::new();
    for result in &results {
        if result.status == MatchStatus::Matched {
            *files_by_row.entry(result.row_index).or_insert(0) += 1;
        }
    }
    let conflicted_rows: HashSet<i64> = files_by_row
        .into_iter()
        .filter(|(_, count)| *count > 1)
        .map(|(row_index, _)| row_index)
        .collect();

    for result in &mut results {
        if result.status != MatchStatus::Matched {
            continue;
        }
        if conflicted_rows.contains(&result.row_index) {
            result.status = MatchStatus::Duplicate;
            result.new_name = None;
            continue;
        }
        let row = &roster.rows[result.row_index as usize];
        result.new_name = Some(build_new_name(segments, &row_values(&roster.headers, row)));
    }

    results
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn normalize_removes_whitespace_and_separator_sets() {
        assert_eq!(normalize_for_match(" 张 三_01 "), "张三01");
        assert_eq!(normalize_for_match("Zhang San-01"), "zhangsan01");
        // 全角空格属空白集，全角括号属分隔符集。
        assert_eq!(normalize_for_match("张　三（2024-001）"), "张三2024001");
        // 不做 NFKC 折叠：全角数字 ≠ 半角数字。
        assert_eq!(normalize_for_match("２０２４"), "２０２４");
    }

    #[test]
    fn normalize_lowercases_with_unicode_default_mapping() {
        // `ẞ` 小写后是 `ß`（不做 case folding）。
        assert_eq!(normalize_for_match("ẞ"), "ß");
        // `İ` 小写后是两个码点。
        assert_eq!(normalize_for_match("İ"), "i\u{0307}");
    }

    #[test]
    fn includes_value_respects_numeric_boundary() {
        assert!(includes_value("张三01", "01"));
        assert!(!includes_value("20190101", "01"));
        assert!(!includes_value("1901", "01"));
        assert!(includes_value("2024001", "2024001"));
        assert!(!includes_value("20240011", "2024001"));
        assert!(!includes_value("20190101张三", "01"));
        assert!(includes_value("张三的作业", "张三"));
        // 空取值不命中任何文件。
        assert!(!includes_value("张三", ""));
    }

    #[test]
    fn extension_helpers_follow_spec() {
        assert_eq!(extension_of("张三.DOCX"), ".docx");
        assert_eq!(extension_of("a.b.c"), ".c");
        assert_eq!(extension_of("张三"), "");
        assert_eq!(extension_of(".gitignore"), "");
        assert_eq!(strip_extension("张三.docx"), "张三");
        assert_eq!(strip_extension("张三.tar.gz"), "张三.tar");
        assert_eq!(strip_extension("张三"), "张三");
        assert_eq!(strip_extension(".gitignore"), ".gitignore");
    }
}
