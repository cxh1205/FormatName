//! 花名册解析与规范化（规范见 spec/roster-normalization.md §3–§8）。
//!
//! 与 `packages/core-ts/src/roster.ts` 同构：纯函数、零文件 IO、零平台 API、零文案。
//!
//! 三条输入路径（分隔文本 / 工作簿 / 矩阵）最终都归一成一张二维字符串表，
//! 再走同一条流水线：清洗（§3）→ 规整结构（§5）→ 生成表头（§6）。
//!
//! 要点：
//! - 清洗用 `text::clean_cell`（显式空白集），不用 `str::trim()`；
//! - 字符串一律按 Unicode 码点处理，不按字节；
//! - 分隔符探测只看**首个非空行**，并列时取候选顺序靠前的（制表符优先）。

use std::collections::HashMap;

use crate::text::{clean_cell, trim_whitespace};
use crate::types::{RosterData, RosterSource};

/// 可参与猜测的分隔符。制表符优先，避免 CSV 里的逗号误判（spec §4.1）。
const DELIMITER_CANDIDATES: [char; 4] = ['\t', ',', ';', '|'];

/// 花名册文件的解析方式（spec §8.1）。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RosterFileKind {
    /// 工作簿：`.xlsx` / `.xls` / `.xlsm`。
    Xlsx,
    /// 分隔文本：`.csv` / `.tsv`。
    Text,
}

/// 按行拆分文本：行分隔是 `LF` 或 `CRLF`（单独的 `CR` 不算行分隔，spec §4.1）。
///
/// 与网页端的 `text.split(/\r?\n/)` 等价：`CRLF` 视作**一个**行分隔，
/// 末尾的换行会多出一个空段。
fn split_lines(text: &str) -> Vec<&str> {
    let bytes = text.as_bytes();
    let mut lines: Vec<&str> = Vec::new();
    let mut start = 0usize;
    let mut index = 0usize;

    while index < bytes.len() {
        if bytes[index] == b'\n' {
            let mut end = index;
            if end > start && bytes[end - 1] == b'\r' {
                end -= 1;
            }
            lines.push(&text[start..end]);
            index += 1;
            start = index;
        } else {
            index += 1;
        }
    }

    lines.push(&text[start..]);
    lines
}

/// 猜测分隔符：看首个非空行里哪个候选出现次数最多（并列取候选顺序靠前的）。
///
/// 出现次数按子串出现次数计算，**不排除引号内的出现**（spec §4.1）。
pub fn detect_delimiter(text: &str) -> char {
    let first_line = split_lines(text)
        .into_iter()
        .find(|line| !trim_whitespace(line).is_empty())
        .unwrap_or("");

    let mut best = DELIMITER_CANDIDATES[0];
    let mut best_count = 0usize;
    for candidate in DELIMITER_CANDIDATES {
        let count = first_line.matches(candidate).count();
        if count > best_count {
            best = candidate;
            best_count = count;
        }
    }
    best
}

/// csv crate 能接受的分隔符：单个 ASCII 字符，且不是引号 / 换行 / NUL。
fn csv_delimiter(delimiter: char) -> Option<u8> {
    if !delimiter.is_ascii() {
        return None;
    }
    let byte = delimiter as u8;
    if matches!(byte, 0x00 | b'\r' | b'\n' | b'"' | 0xFF) {
        return None;
    }
    Some(byte)
}

/// 解析分隔文本（CSV / TSV / 分号分隔）。支持引号包裹与字段内换行。
///
/// 引号语义与网页端一致（spec §4.2）：
/// - 双引号包裹的字段去掉外层引号，字段内的 `""` 还原成一个 `"`；
/// - 字段内可以含分隔符与换行；
/// - 行首的 `U+FEFF` 在解析前剥离（§4.3）。
///
/// 全空行由 `normalize_table` 统一丢弃（§5.1），这里不做额外过滤。
pub fn parse_delimited_text(text: &str, delimiter: char) -> Vec<Vec<String>> {
    let without_bom = text.strip_prefix('\u{FEFF}').unwrap_or(text);

    let Some(byte) = csv_delimiter(delimiter) else {
        return parse_delimited_text_fallback(without_bom, delimiter);
    };

    let mut reader = csv::ReaderBuilder::new()
        .delimiter(byte)
        .has_headers(false)
        .flexible(true)
        // 只按 LF 结束记录：CRLF 里的 CR 留在字段里，随后由 clean_cell 规整成 LF；
        // 单独的 CR 不分行（与网页端的 PapaParse 一致）。
        .terminator(csv::Terminator::Any(b'\n'))
        .from_reader(without_bom.as_bytes());

    let mut rows: Vec<Vec<String>> = Vec::new();
    for record in reader.records() {
        // 解析出错就到此为止：花名册是尽力而为的输入，不因为一格坏数据整体失败。
        let Ok(record) = record else {
            break;
        };
        rows.push(record.iter().map(clean_cell).collect());
    }
    rows
}

/// 手工解析：分隔符不是 csv crate 能接受的 ASCII 字符时兜底（spec §4.2）。
///
/// 引号语义与 csv crate 一致：双引号包裹的字段里 `""` 还原成一个 `"`，
/// 字段内可以含分隔符与换行（`CRLF` 视作一个换行）。
fn parse_delimited_text_fallback(text: &str, delimiter: char) -> Vec<Vec<String>> {
    let mut rows: Vec<Vec<String>> = Vec::new();
    let mut fields: Vec<String> = Vec::new();
    let mut field = String::new();
    let mut in_quotes = false;
    let mut chars = text.chars().peekable();

    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    field.push('"');
                } else {
                    in_quotes = false;
                }
            } else {
                field.push(ch);
            }
            continue;
        }

        match ch {
            '"' => in_quotes = true,
            c if c == delimiter => fields.push(std::mem::take(&mut field)),
            '\n' => {
                fields.push(std::mem::take(&mut field));
                rows.push(std::mem::take(&mut fields));
            }
            '\r' => {
                // CRLF 视作一个换行；单独的 CR 不分行（与网页端的 PapaParse 一致）。
                if chars.peek() == Some(&'\n') {
                    chars.next();
                    fields.push(std::mem::take(&mut field));
                    rows.push(std::mem::take(&mut fields));
                } else {
                    field.push(ch);
                }
            }
            _ => field.push(ch),
        }
    }

    if !field.is_empty() || !fields.is_empty() {
        fields.push(field);
        rows.push(fields);
    }

    rows.into_iter()
        .map(|row| row.iter().map(|cell| clean_cell(cell)).collect())
        .collect()
}

/// 规整二维表：去全空行、补齐行宽到最大列数、去掉全空的尾部列。
///
/// 这一步之后，任何一行的长度都等于列数，后续按列取值不会越界（spec §5）。
pub fn normalize_table(matrix: Vec<Vec<String>>) -> Vec<Vec<String>> {
    let rows: Vec<Vec<String>> = matrix
        .into_iter()
        .map(|row| {
            row.into_iter()
                .map(|cell| clean_cell(&cell))
                .collect::<Vec<String>>()
        })
        .filter(|row| row.iter().any(|cell| !cell.is_empty()))
        .collect();
    if rows.is_empty() {
        return Vec::new();
    }

    let width = rows.iter().map(|row| row.len()).max().unwrap_or(0);
    let padded: Vec<Vec<String>> = rows
        .into_iter()
        .map(|mut row| {
            row.resize(width, String::new());
            row
        })
        .collect();

    // 去掉尾部整列为空的列（只删尾部，中间的空列保留）。
    let mut last_used = width as i64 - 1;
    while last_used >= 0 && padded.iter().all(|row| row[last_used as usize].is_empty()) {
        last_used -= 1;
    }
    if last_used < 0 {
        return Vec::new();
    }

    let columns = (last_used + 1) as usize;
    padded
        .into_iter()
        .map(|row| row.into_iter().take(columns).collect())
        .collect()
}

/// 表头去重：空白表头按列序生成「第 N 列」，重名列追加序号（spec §6）。
pub fn dedupe_headers(headers: &[String]) -> Vec<String> {
    let mut seen: HashMap<String, usize> = HashMap::new();

    headers
        .iter()
        .enumerate()
        .map(|(index, header)| {
            let trimmed = trim_whitespace(header);
            let base = if trimmed.is_empty() {
                format!("第 {} 列", index + 1)
            } else {
                trimmed.to_string()
            };
            let count = seen.entry(base.clone()).or_insert(0);
            *count += 1;
            if *count == 1 {
                base
            } else {
                format!("{base} ({count})")
            }
        })
        .collect()
}

/// 二维表 → 花名册。
///
/// `has_header` 为 `false` 时自动生成「第 N 列」表头，并把首行当作数据行（spec §5.4）。
/// 解析不出数据行时返回 `None`（不是空对象、不是空数组）。
pub fn table_to_roster(
    matrix: Vec<Vec<String>>,
    has_header: bool,
    source: RosterSource,
) -> Option<RosterData> {
    let table = normalize_table(matrix);
    if table.is_empty() {
        return None;
    }

    let width = table[0].len();
    let header_row = if has_header {
        table[0].clone()
    } else {
        (1..=width).map(|index| format!("第 {index} 列")).collect()
    };
    let data_rows = if has_header {
        table[1..].to_vec()
    } else {
        table.clone()
    };
    if data_rows.is_empty() {
        return None;
    }

    Some(RosterData {
        headers: dedupe_headers(&header_row),
        rows: data_rows,
        source,
    })
}

/// 分隔文本 → 花名册（一步到位）。
///
/// `delimiter` 为 `None` 时按 §4.1 自动探测。
pub fn roster_from_text(
    text: &str,
    delimiter: Option<char>,
    has_header: bool,
    source: RosterSource,
) -> Option<RosterData> {
    let delimiter = delimiter.unwrap_or_else(|| detect_delimiter(text));
    let matrix = parse_delimited_text(text, delimiter);
    table_to_roster(matrix, has_header, source)
}

/// 二维表 → 花名册（与 `table_to_roster` 等价，语义更直白）。
pub fn roster_from_matrix(
    matrix: Vec<Vec<String>>,
    has_header: bool,
    source: RosterSource,
) -> Option<RosterData> {
    table_to_roster(matrix, has_header, source)
}

/// 花名册文件走哪种解析器（spec §8.1）。
///
/// 先看扩展名，拿不到时看 MIME。`.txt` 不作为花名册来源，这里明确不支持。
pub fn roster_file_kind(file_name: &str, mime_type: &str) -> Option<RosterFileKind> {
    let name = file_name.to_lowercase();
    if [".xlsx", ".xls", ".xlsm"]
        .iter()
        .any(|extension| name.ends_with(extension))
    {
        return Some(RosterFileKind::Xlsx);
    }
    if [".csv", ".tsv"]
        .iter()
        .any(|extension| name.ends_with(extension))
    {
        return Some(RosterFileKind::Text);
    }

    let mime = mime_type.to_lowercase();
    if mime.contains("spreadsheet") || mime.contains("excel") || mime.contains("sheet") {
        return Some(RosterFileKind::Xlsx);
    }
    if mime == "text/csv" || mime == "text/tab-separated-values" {
        return Some(RosterFileKind::Text);
    }
    None
}

/// 文本类花名册的来源标记：`.csv` 记为 `csv`，其余按纯文本粘贴处理（spec §8.1）。
pub fn roster_source_of(file_name: &str) -> RosterSource {
    if file_name.to_lowercase().ends_with(".csv") {
        RosterSource::Csv
    } else {
        RosterSource::ClipboardText
    }
}

/// 把已解析的花名册还原成二维表，用于预览与重新编排表头。
pub fn roster_to_table(roster: &RosterData) -> Vec<Vec<String>> {
    let mut table = Vec::with_capacity(roster.rows.len() + 1);
    table.push(roster.headers.clone());
    table.extend(roster.rows.iter().cloned());
    table
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::types::RosterSource;

    #[test]
    fn 分隔符探测取候选顺序靠前的() {
        assert_eq!(detect_delimiter("姓名\t学号"), '\t');
        assert_eq!(detect_delimiter("姓名,学号"), ',');
        assert_eq!(detect_delimiter("姓名;学号"), ';');
        assert_eq!(detect_delimiter("姓名|学号"), '|');
        // 逗号与分号各一次：逗号在候选顺序里靠前。
        assert_eq!(detect_delimiter("姓名,备注;附注"), ',');
        // 全都没有：取候选顺序第一个（制表符）。
        assert_eq!(detect_delimiter("姓名 学号"), '\t');
    }

    #[test]
    fn 分隔符探测只看首个非空行() {
        assert_eq!(detect_delimiter("\n\n姓名,学号\n张三;李四"), ',');
    }

    #[test]
    fn 引号字段里的分隔符与换行保留() {
        let rows = parse_delimited_text("姓名,备注\n\"张,三\",\"第一行\n第二行\"\n", ',');
        assert_eq!(
            rows,
            vec![
                vec!["姓名".to_string(), "备注".to_string()],
                vec!["张,三".to_string(), "第一行\n第二行".to_string()],
            ]
        );
    }

    #[test]
    fn 引号里的两个引号还原成一个() {
        let rows = parse_delimited_text("\"他说\"\"好\"\"\"", ',');
        assert_eq!(rows, vec![vec!["他说\"好\"".to_string()]]);
    }

    #[test]
    fn 行首_bom_被剥离() {
        let rows = parse_delimited_text("\u{FEFF}姓名,学号\n", ',');
        assert_eq!(rows, vec![vec!["姓名".to_string(), "学号".to_string()]]);
    }

    #[test]
    fn 规整删除全空行并补齐行宽() {
        let matrix = vec![
            vec!["姓名".to_string(), "学号".to_string()],
            vec!["".to_string(), "".to_string()],
            vec!["张三".to_string()],
        ];
        let table = normalize_table(matrix);
        assert_eq!(
            table,
            vec![
                vec!["姓名".to_string(), "学号".to_string()],
                vec!["张三".to_string(), "".to_string()],
            ]
        );
    }

    #[test]
    fn 规整删除尾部空列但保留中间空列() {
        let matrix = vec![
            vec!["姓名".to_string(), "".to_string(), "".to_string()],
            vec!["张三".to_string(), "一班".to_string(), "".to_string()],
        ];
        let table = normalize_table(matrix);
        assert_eq!(
            table,
            vec![
                vec!["姓名".to_string(), "".to_string()],
                vec!["张三".to_string(), "一班".to_string()],
            ]
        );
    }

    #[test]
    fn 表头去重追加序号() {
        let headers = dedupe_headers(&[
            "姓名".to_string(),
            "姓名".to_string(),
            "  ".to_string(),
            "姓名".to_string(),
        ]);
        assert_eq!(
            headers,
            vec![
                "姓名".to_string(),
                "姓名 (2)".to_string(),
                "第 3 列".to_string(),
                "姓名 (3)".to_string(),
            ]
        );
    }

    #[test]
    fn 没有数据行时返回空() {
        let matrix = vec![vec!["姓名".to_string(), "学号".to_string()]];
        assert_eq!(table_to_roster(matrix, true, RosterSource::Csv), None);
    }

    #[test]
    fn 文件类型分派忽略_txt() {
        assert_eq!(
            roster_file_kind("花名册.csv", ""),
            Some(RosterFileKind::Text)
        );
        assert_eq!(
            roster_file_kind("花名册.XLSX", ""),
            Some(RosterFileKind::Xlsx)
        );
        assert_eq!(roster_file_kind("花名册.txt", ""), None);
        assert_eq!(
            roster_file_kind("花名册", "text/csv"),
            Some(RosterFileKind::Text)
        );
        assert_eq!(
            roster_file_kind("花名册", "application/vnd.ms-excel"),
            Some(RosterFileKind::Xlsx)
        );
    }

    #[test]
    fn 来源按扩展名判定() {
        assert_eq!(roster_source_of("花名册.csv"), RosterSource::Csv);
        assert_eq!(roster_source_of("花名册.tsv"), RosterSource::ClipboardText);
    }
}
