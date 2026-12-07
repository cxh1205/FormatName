//! 文件名非法字符检测（规范见 spec/file-list.md §5）。
//!
//! 与 `naming.rs` 的 `sanitize_file_name` 使用同一组字符，但这里的目的是「提示」而不是「清理」：
//! 用户填了非法字符时要醒目标红，不能让它在预览里悄悄消失。
//!
//! 核心只返回数据，不返回文案：`ColumnIssue` 里没有 `message`，
//! 展示文案由外壳按 `spec/messages/*.json` 拼装。
//!
//! 与 `packages/core-ts/src/filename.ts` 同构。

use serde::{Deserialize, Serialize};

use crate::types::RosterData;

/// Windows / macOS / Linux 都不接受（或会造成歧义）的文件名字符。
pub const ILLEGAL_FILENAME_CHARS: [char; 9] = ['\\', '/', ':', '*', '?', '"', '<', '>', '|'];

/// 某一列里的非法字符统计。核心只返回数据，不返回文案。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ColumnIssue {
    /// 表头原文。
    pub header: String,
    /// 含非法字符的单元格数量。
    pub invalid_cells: usize,
    /// 该列出现过的非法字符（去重、按首次出现顺序）。
    pub chars: Vec<String>,
}

/// 控制字符（码点 < U+0020）也属于非法。
///
/// U+0020（空格）本身不是非法字符；U+007F（DEL）**不是**控制字符，不算非法。
pub fn is_control_char(ch: char) -> bool {
    (ch as u32) < 0x20
}

/// 把字符转成可读形式：控制字符显示成 `U+XXXX`（大写十六进制、4 位）。
pub fn display_char(ch: char) -> String {
    if is_control_char(ch) {
        format!("U+{:04X}", ch as u32)
    } else {
        ch.to_string()
    }
}

/// 返回文本里出现的非法字符（去重、保持出现顺序）。
pub fn illegal_chars_in(value: &str) -> Vec<char> {
    let mut found: Vec<char> = Vec::new();
    for ch in value.chars() {
        let illegal = is_control_char(ch) || ILLEGAL_FILENAME_CHARS.contains(&ch);
        if illegal && !found.contains(&ch) {
            found.push(ch);
        }
    }
    found
}

/// 文本里是否含非法字符。
pub fn has_illegal_chars(value: &str) -> bool {
    !illegal_chars_in(value).is_empty()
}

/// 「/、?、*」这种可读的字符清单（用 `、` 连接）。
pub fn illegal_chars_label(chars: &[char]) -> String {
    chars
        .iter()
        .map(|ch| display_char(*ch))
        .collect::<Vec<String>>()
        .join("、")
}

/// 扫描花名册每列的非法字符。
///
/// 只报告真正出现非法字符的列（`invalid_cells > 0`）；行里缺列按空串处理。
/// 表头重复时按 Map 语义覆盖：后出现的同名列覆盖先出现的，位置不变。
pub fn find_column_issues(roster: Option<&RosterData>) -> Vec<ColumnIssue> {
    let Some(roster) = roster else {
        return Vec::new();
    };

    let mut issues: Vec<ColumnIssue> = Vec::new();

    for (column_index, header) in roster.headers.iter().enumerate() {
        let mut invalid_cells = 0usize;
        let mut chars: Vec<char> = Vec::new();

        for row in &roster.rows {
            let value = row.get(column_index).map(String::as_str).unwrap_or("");
            let found = illegal_chars_in(value);
            if found.is_empty() {
                continue;
            }
            invalid_cells += 1;
            for ch in found {
                if !chars.contains(&ch) {
                    chars.push(ch);
                }
            }
        }

        if invalid_cells == 0 {
            continue;
        }

        let issue = ColumnIssue {
            header: header.clone(),
            invalid_cells,
            chars: chars.iter().map(|ch| ch.to_string()).collect(),
        };

        // Map 语义：同键覆盖，插入位置不变。
        match issues.iter_mut().find(|item| item.header == *header) {
            Some(existing) => *existing = issue,
            None => issues.push(issue),
        }
    }

    issues
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn 非法字符按出现顺序去重() {
        let found = illegal_chars_in("张三/李四:01?");
        assert_eq!(found, vec!['/', ':', '?']);
        assert!(illegal_chars_in("正常名字").is_empty());
    }

    #[test]
    fn 控制字符算非法() {
        assert_eq!(illegal_chars_in("a\u{1}b"), vec!['\u{1}']);
        assert!(!is_control_char('\u{7f}'));
        assert!(!is_control_char('\u{1f600}'));
    }

    #[test]
    fn 显示形式() {
        assert_eq!(display_char('\u{1}'), "U+0001");
        assert_eq!(display_char('/'), "/");
        assert_eq!(illegal_chars_label(&['/', '?']), "/、?");
    }
}
