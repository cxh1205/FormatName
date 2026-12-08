//! 列统计（契约见 `spec/keyword-policy.md` §1）。
//!
//! 与 `packages/core-ts/src/keywords.ts` 同构：纯函数、零文件 IO、零平台 API、零文案。
//!
//! 要点：
//! - 单元格取值先按**显式空白集**裁掉首尾空白（`text::trim_whitespace`），
//!   不用 `str::trim()`：后者多含 `U+0085`、少含 `U+FEFF`，两端会漂移（spec §1.1 / §6 C6）；
//! - 裁剪后为空的单元格是空值：不计入非空数、不参与唯一性、不计入长度与位数；
//! - `maxDigits` 与 `maxLength` 都按 **Unicode 码点** 计（不是 UTF-16 码元，spec §1.3）。

use std::collections::HashMap;

use crate::text;
use crate::types::{RosterColumnStats, RosterData};

/// 单列里重复出现的取值及次数。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DuplicateValueGroup {
    /// 取值原文（已裁掉首尾空白）。
    pub value: String,
    /// 出现次数。
    pub count: usize,
}

/// 纯数字判定：等价于 TS 的 `/^[0-9]+$/`。
///
/// 只认 ASCII `0–9`：不含符号、正负号、小数点、千分位与全角数字（spec §1.2）。
fn is_numeric_value(value: &str) -> bool {
    !value.is_empty() && value.bytes().all(|byte| byte.is_ascii_digit())
}

/// 取某列的全部非空单元格。
///
/// 行宽不足时按空串处理；首尾空白按显式空白集裁掉；中间空白保留。
pub fn column_values(roster: &RosterData, index: usize) -> Vec<String> {
    roster
        .rows
        .iter()
        .map(|row| match row.get(index) {
            Some(cell) => text::trim_whitespace(cell).to_string(),
            None => String::new(),
        })
        .filter(|value| !value.is_empty())
        .collect()
}

/// 统计每一列：非空数、唯一值数、重复组数、非空率、最大位数与最大长度。
///
/// 输出与 `roster.headers` 等长、同序：`stats[index].index == index`。
pub fn compute_column_stats(roster: &RosterData) -> Vec<RosterColumnStats> {
    let total = roster.rows.len();
    roster
        .headers
        .iter()
        .enumerate()
        .map(|(index, header)| {
            let values = column_values(roster, index);

            let mut counts: HashMap<&str, usize> = HashMap::new();
            for value in &values {
                *counts.entry(value.as_str()).or_insert(0) += 1;
            }
            let duplicate_groups = counts.values().filter(|count| **count > 1).count();

            // 空列不是「空集全真」：`allNumeric` 为 `false`。
            let all_numeric =
                !values.is_empty() && values.iter().all(|value| is_numeric_value(value));

            // 位数与长度都按 Unicode 码点计。
            let max_digits = if all_numeric {
                values
                    .iter()
                    .map(|value| value.chars().count())
                    .max()
                    .unwrap_or(0)
            } else {
                0
            };
            let max_length = values
                .iter()
                .map(|value| value.chars().count())
                .max()
                .unwrap_or(0);

            RosterColumnStats {
                index,
                header: header.clone(),
                non_empty: values.len(),
                unique: counts.len(),
                duplicate_groups,
                // 不四舍五入；行数为 0 时是 0 而不是 `NaN`。
                non_empty_rate: if total == 0 {
                    0.0
                } else {
                    values.len() as f64 / total as f64
                },
                all_numeric,
                max_digits,
                max_length,
            }
        })
        .collect()
}

/// 规范入口：列统计（spec §0.4）。
pub fn column_stats(roster: &RosterData) -> Vec<RosterColumnStats> {
    compute_column_stats(roster)
}

/// 单列里重复出现的取值及次数，按次数降序、同次数按码点升序。
pub fn duplicate_value_groups(roster: &RosterData, index: usize) -> Vec<DuplicateValueGroup> {
    let mut counts: HashMap<String, usize> = HashMap::new();
    for value in column_values(roster, index) {
        *counts.entry(value).or_insert(0) += 1;
    }
    let mut groups: Vec<DuplicateValueGroup> = counts
        .into_iter()
        .filter(|(_, count)| *count > 1)
        .map(|(value, count)| DuplicateValueGroup { value, count })
        .collect();
    groups.sort_by(|left, right| {
        right
            .count
            .cmp(&left.count)
            .then_with(|| text::compare_by_code_point(&left.value, &right.value))
    });
    groups
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::types::RosterSource;

    fn roster(headers: &[&str], rows: &[&[&str]]) -> RosterData {
        RosterData {
            headers: headers.iter().map(|item| (*item).to_string()).collect(),
            rows: rows
                .iter()
                .map(|row| row.iter().map(|item| (*item).to_string()).collect())
                .collect(),
            source: RosterSource::Csv,
        }
    }

    #[test]
    fn max_length_counts_code_points() {
        // emoji 记 1 个码点，组合字符 `e` + U+0301 记 2 个码点。
        let stats = column_stats(&roster(
            &["emoji", "combining"],
            &[&["\u{1F600}", "e\u{0301}"]],
        ));
        assert_eq!(stats[0].max_length, 1);
        assert_eq!(stats[1].max_length, 2);
    }

    #[test]
    fn empty_row_gives_zero_rate() {
        let stats = column_stats(&roster(&["a"], &[]));
        assert_eq!(stats[0].non_empty, 0);
        assert_eq!(stats[0].unique, 0);
        assert_eq!(stats[0].non_empty_rate, 0.0);
        assert!(!stats[0].all_numeric);
        assert_eq!(stats[0].max_digits, 0);
        assert_eq!(stats[0].max_length, 0);
    }

    #[test]
    fn short_rows_count_as_empty_cells() {
        let stats = column_stats(&roster(&["a", "b"], &[&["x"]]));
        assert_eq!(stats[1].non_empty, 0);
        assert_eq!(stats[1].unique, 0);
    }

    #[test]
    fn duplicate_groups_count_distinct_repeated_values() {
        let stats = column_stats(&roster(&["a"], &[&["x"], &["x"], &["y"], &["y"], &["z"]]));
        assert_eq!(stats[0].unique, 3);
        assert_eq!(stats[0].duplicate_groups, 2);
    }

    #[test]
    fn numeric_columns_keep_leading_zeros() {
        let stats = column_stats(&roster(&["a"], &[&["001"], &["002"], &["001"], &["12345"]]));
        assert!(stats[0].all_numeric);
        assert_eq!(stats[0].max_digits, 5);
        assert_eq!(stats[0].duplicate_groups, 1);
    }

    #[test]
    fn whitespace_only_cells_are_empty() {
        let stats = column_stats(&roster(&["a", "b"], &[&[" x ", "   "], &["y", "\t"]]));
        assert_eq!(stats[0].non_empty, 2);
        assert_eq!(stats[1].non_empty, 0);
    }
}
