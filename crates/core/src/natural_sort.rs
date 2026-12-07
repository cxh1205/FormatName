//! 自然排序（规范见 spec/file-list.md §4）。
//!
//! 规则：
//! - 数字段按数值比较，所以 `file2` 排在 `file10` 前面；
//! - 数字段与文字段相邻时数字在前（`1.txt` 在 `a.txt` 前）；
//! - 数值相同则前导零少的在前（`3.txt` 在 `0003.txt` 前）；
//! - 文字段先做 ASCII 大小写折叠，再按**码点**比较；
//! - 完全相等时保持原顺序（稳定排序）。
//!
//! 不使用 localeCompare：`crates/core` 没有 ICU 排序库，locale 结果随 ICU 版本与平台变化，
//! 跨端不可复现，一致性夹具无法逐字节断言。
//!
//! 与 `packages/core-ts/src/naturalSort.ts` 同构。

use std::cmp::Ordering;

use crate::text::{compare_by_code_point, fold_ascii_case};

/// 把字符串切成「数字段 / 文字段」交替的连续段。
///
/// - 数字段：连续的 ASCII 数字 `0`–`9`；
/// - 文字段：连续的非 ASCII 数字字符。
///
/// 例：`"file10.txt"` → `["file", "10", ".txt"]`；`""` → `[]`。
pub fn split_chunks(value: &str) -> Vec<&str> {
    let mut chunks: Vec<&str> = Vec::new();
    let mut start = 0usize;
    let mut current_numeric: Option<bool> = None;

    for (index, ch) in value.char_indices() {
        let numeric = ch.is_ascii_digit();
        match current_numeric {
            None => current_numeric = Some(numeric),
            Some(previous) if previous == numeric => {}
            Some(_) => {
                chunks.push(&value[start..index]);
                start = index;
                current_numeric = Some(numeric);
            }
        }
    }

    if current_numeric.is_some() {
        chunks.push(&value[start..]);
    }
    chunks
}

/// 段是否全是 ASCII 数字（空串不算数字段）。
fn is_numeric_chunk(chunk: &str) -> bool {
    !chunk.is_empty() && chunk.chars().all(|ch| ch.is_ascii_digit())
}

/// 比较两个数字段：去前导零后按长度、再按字典序比较；完全相同则比较原始长度。
fn compare_numeric(left: &str, right: &str) -> Ordering {
    let left_trimmed = trim_leading_zeros(left);
    let right_trimmed = trim_leading_zeros(right);

    match left_trimmed.len().cmp(&right_trimmed.len()) {
        Ordering::Equal => {}
        other => return other,
    }

    // 两段都是 ASCII 数字，按字节比较与按码点比较等价。
    match left_trimmed.cmp(right_trimmed) {
        Ordering::Equal => code_point_len(left).cmp(&code_point_len(right)),
        other => other,
    }
}

/// 去掉前导零；全是零时记为 `"0"`。
fn trim_leading_zeros(value: &str) -> &str {
    let trimmed = value.trim_start_matches('0');
    if trimmed.is_empty() { "0" } else { trimmed }
}

/// 码点个数（数字段全是 ASCII，字节数与码点数一致）。
fn code_point_len(value: &str) -> usize {
    value.chars().count()
}

/// 比较两个文字段：先折叠 ASCII 大小写，再按码点比较。
fn compare_text(left: &str, right: &str) -> Ordering {
    compare_by_code_point(&fold_ascii_case(left), &fold_ascii_case(right))
}

/// 自然比较：返回 `-1` / `0` / `1`（只表示符号，不表示差距大小）。
pub fn natural_compare(left: &str, right: &str) -> i32 {
    match compare_order(left, right) {
        Ordering::Less => -1,
        Ordering::Equal => 0,
        Ordering::Greater => 1,
    }
}

/// 自然比较（内部用 `Ordering`）。
fn compare_order(left: &str, right: &str) -> Ordering {
    if left == right {
        return Ordering::Equal;
    }

    let left_chunks = split_chunks(left);
    let right_chunks = split_chunks(right);
    let limit = left_chunks.len().min(right_chunks.len());

    for index in 0..limit {
        let left_chunk = left_chunks[index];
        let right_chunk = right_chunks[index];
        let left_numeric = is_numeric_chunk(left_chunk);
        let right_numeric = is_numeric_chunk(right_chunk);

        if left_numeric && right_numeric {
            let compared = compare_numeric(left_chunk, right_chunk);
            if compared != Ordering::Equal {
                return compared;
            }
            continue;
        }

        // 只有一方是数字段：数字段在前。
        if left_numeric != right_numeric {
            return if left_numeric {
                Ordering::Less
            } else {
                Ordering::Greater
            };
        }

        let compared = compare_text(left_chunk, right_chunk);
        if compared != Ordering::Equal {
            return compared;
        }
    }

    // 段数不同：段数少的在前。
    left_chunks.len().cmp(&right_chunks.len())
}

/// 按某个键自然排序；键完全相同时保持原顺序（稳定排序）。
///
/// 返回**新数组**，不修改入参、不修改元素。
pub fn natural_sort_by<T, F>(items: &[T], selector: F) -> Vec<T>
where
    T: Clone,
    F: Fn(&T) -> String,
{
    let mut indexed: Vec<(usize, T, String)> = items
        .iter()
        .enumerate()
        .map(|(index, item)| (index, item.clone(), selector(item)))
        .collect();

    indexed
        .sort_by(|left, right| compare_order(&left.2, &right.2).then_with(|| left.0.cmp(&right.0)));

    indexed.into_iter().map(|(_, item, _)| item).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn 分段按数字与文字交替() {
        assert_eq!(split_chunks("file10.txt"), vec!["file", "10", ".txt"]);
        assert_eq!(split_chunks("第1章"), vec!["第", "1", "章"]);
        assert_eq!(split_chunks(""), Vec::<&str>::new());
        // 非 ASCII 数字（阿拉伯-印度数字）算文字段。
        assert_eq!(split_chunks("١٢"), vec!["١٢"]);
    }

    #[test]
    fn 数字段按数值比较() {
        assert_eq!(natural_compare("2", "10"), -1);
        assert_eq!(natural_compare("10", "2"), 1);
        assert_eq!(natural_compare("3", "0003"), -1);
        assert_eq!(natural_compare("0003", "3"), 1);
        assert_eq!(natural_compare("0", "00"), -1);
        assert_eq!(natural_compare("7", "007"), -1);
    }

    #[test]
    fn 文字段折叠大小写后按码点比较() {
        assert_eq!(natural_compare("a", "B"), -1);
        assert_eq!(natural_compare("A", "a"), 0);
        // 非 ASCII 字母不折叠：Ä(U+00C4) < ä(U+00E4)。
        assert_eq!(natural_compare("Ä", "ä"), -1);
    }

    #[test]
    fn 排序稳定() {
        let items = vec![
            "b.txt".to_string(),
            "B.txt".to_string(),
            "a.txt".to_string(),
        ];
        let sorted = natural_sort_by(&items, |item| item.clone());
        assert_eq!(sorted, vec!["a.txt", "b.txt", "B.txt"]);
    }
}
