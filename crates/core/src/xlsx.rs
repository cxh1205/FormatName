//! 工作簿（xlsx / xls）读取（规范见 spec/roster-normalization.md §2、§7）。
//!
//! 与 `packages/core-ts/src/xlsx.ts` 同构：纯逻辑、零文件 IO、零平台 API、零文案。
//! 输入只有**内存里的字节**，用 `calamine` 的 `open_workbook_auto_from_rs` 打开，
//! 不碰文件系统、不依赖扩展名。
//!
//! 关键约束（§7.2）：
//! - 读**原始值**，不按显示格式渲染；
//! - 单元格类型按读取器报告的类型判定：日期单元格按序列值换算，其余按数值换算；
//! - 公式取缓存值，不重算；没有缓存值按空处理；
//! - 错误值输出错误码文本；
//! - 合并单元格不展开，只有锚点有值；
//! - 默认取第一个**非空**工作表。

use std::io::Cursor;
use std::sync::OnceLock;

use calamine::{CellErrorType, Data, Range, Reader, Sheets, open_workbook_auto_from_rs};
use regex::Regex;

use crate::roster::{normalize_table, table_to_roster};
use crate::text::clean_cell;
use crate::types::{RosterData, RosterSource};

/// 工作表选择（spec §7.1）。
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SheetSelector {
    /// 按工作表名精确匹配（区分大小写）。
    Name(String),
    /// 按 **1 起始**的工作表序号。
    Index(usize),
}

/// 工作簿解析失败的原因码（只回码，不产出文案）。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum WorkbookError {
    /// 字节不是可解析的工作簿。
    ParseFailed,
    /// 指定的工作表不存在（按名称或按序号都没找到）。
    SheetNotFound,
}

/// 工作表内容：二维字符串表。
type SheetMatrix = Vec<Vec<String>>;

/// 工作簿里的一个工作表：名字 + 内容。
type WorkbookSheet = (String, SheetMatrix);

/// 整数（双精度上的整数值）的精确十进制表示：无小数点、无千分位、无指数。
///
/// 与网页端 `BigInt(value).toString()` 等价：`0` 与 `-0` 都输出 `0`。
fn format_integer(value: f64) -> String {
    if value == 0.0 {
        return "0".to_string();
    }
    format!("{value:.0}")
}

/// 数值 → 字符串（spec §2.2）。
///
/// 整数输出精确十进制；非整数先四舍五入到 15 位有效数字，
/// 再取最短可往返十进制（普通十进制，禁用指数记法）。
pub fn number_to_string(value: f64) -> String {
    if !value.is_finite() {
        return String::new();
    }
    if value.fract() == 0.0 {
        return format_integer(value);
    }

    // 四舍五入到 15 位有效数字（等价于网页端的 `toPrecision(15)`）。
    let rounded = format!("{value:.14e}").parse::<f64>().unwrap_or(value);
    if rounded.fract() == 0.0 {
        return format_integer(rounded);
    }

    // Rust 的浮点 `Display` 已经是「最短可往返 + 普通十进制」，与网页端
    // `String(rounded)` 展开指数后的结果一致。
    let text = format!("{rounded}");
    if !text.contains('.') {
        return text;
    }
    let trimmed = text.trim_end_matches('0');
    trimmed.strip_suffix('.').unwrap_or(trimmed).to_string()
}

/// 公历日期 → 自 1970-01-01 起的天数（Howard Hinnant 的 civil 算法，UTC）。
fn days_from_civil(year: i64, month: i64, day: i64) -> i64 {
    let year = if month <= 2 { year - 1 } else { year };
    let era = if year >= 0 { year } else { year - 399 } / 400;
    let year_of_era = year - era * 400;
    let month_index = if month > 2 { month - 3 } else { month + 9 };
    let day_of_year = (153 * month_index + 2) / 5 + day - 1;
    let day_of_era = year_of_era * 365 + year_of_era / 4 - year_of_era / 100 + day_of_year;
    era * 146097 + day_of_era - 719468
}

/// 自 1970-01-01 起的天数 → 公历日期（Howard Hinnant 的 civil 算法，UTC）。
fn civil_from_days(days: i64) -> (i64, i64, i64) {
    let shifted = days + 719468;
    let era = if shifted >= 0 {
        shifted
    } else {
        shifted - 146096
    } / 146097;
    let day_of_era = shifted - era * 146097;
    let year_of_era =
        (day_of_era - day_of_era / 1460 + day_of_era / 36524 - day_of_era / 146096) / 365;
    let year = year_of_era + era * 400;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month_index = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * month_index + 2) / 5 + 1;
    let month = if month_index < 10 {
        month_index + 3
    } else {
        month_index - 9
    };
    (if month <= 2 { year + 1 } else { year }, month, day)
}

/// Excel 序列值 → 日期或日期时间字符串（spec §2.3，含 1900 闰年 bug 修正）。
///
/// 全部按 UTC 计算，不引入本地时区；同一份文件在任何时区解析出的结果相同。
pub fn excel_serial_to_string(serial: f64) -> String {
    if !serial.is_finite() {
        return String::new();
    }

    // 四舍五入到整秒，不足 1 秒的余数丢弃。
    let total = (serial * 86400.0).round() as i64;
    let days = total.div_euclid(86400);
    let rest = total.rem_euclid(86400);

    let (year, month, day) = if days == 60 {
        // Excel 虚构日：1900 年并不是闰年。
        (1900, 2, 29)
    } else {
        // 基准是 1899-12-31；序列值 ≥ 61 的结果早 1 天，抵消 Excel 的闰年错误。
        let offset = if days <= 59 { days } else { days - 1 };
        civil_from_days(days_from_civil(1899, 12, 31) + offset)
    };

    let date_text = format!("{year:04}-{month:02}-{day:02}");
    if rest == 0 {
        return date_text;
    }

    let hours = rest / 3600;
    let minutes = (rest % 3600) / 60;
    let seconds = rest % 60;
    format!("{date_text} {hours:02}:{minutes:02}:{seconds:02}")
}

/// 读取器直接给出的 ISO 日期字符串 → 规范化的 `YYYY-MM-DD[ HH:MM:SS]`（spec §2.1）。
fn iso_date_to_string(value: &str) -> String {
    static PATTERN: OnceLock<Regex> = OnceLock::new();
    let pattern = PATTERN.get_or_init(|| {
        Regex::new(r"^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2})(?::(\d{2}))?)?").unwrap()
    });

    let Some(captures) = pattern.captures(value) else {
        return clean_cell(value);
    };
    let date = captures.get(1).map(|item| item.as_str()).unwrap_or("");
    let Some(time) = captures.get(2) else {
        return date.to_string();
    };
    let seconds = captures.get(3).map(|item| item.as_str()).unwrap_or("00");
    format!("{date} {}:{seconds}", time.as_str())
}

/// 错误值 → 错误码文本（spec §2.4）。
fn error_text(kind: &CellErrorType) -> &'static str {
    match kind {
        CellErrorType::Null => "#NULL!",
        CellErrorType::Div0 => "#DIV/0!",
        CellErrorType::Value => "#VALUE!",
        CellErrorType::Ref => "#REF!",
        CellErrorType::Name => "#NAME?",
        CellErrorType::Num => "#NUM!",
        CellErrorType::NA => "#N/A",
        // 码表里没有的错误码统一按「其它」处理。
        _ => "#ERROR",
    }
}

/// 单元格 → 字符串（spec §2、§7.2）。
fn cell_to_string(cell: &Data) -> String {
    match cell {
        Data::Empty => String::new(),
        Data::Error(kind) => error_text(kind).to_string(),
        Data::Bool(value) => if *value { "TRUE" } else { "FALSE" }.to_string(),
        // 日期单元格：按序列值换算，与显示格式无关。
        Data::DateTime(value) => excel_serial_to_string(value.as_f64()),
        Data::DateTimeIso(text) => iso_date_to_string(text),
        Data::DurationIso(text) => clean_cell(text),
        Data::String(text) => clean_cell(text),
        Data::Int(value) => value.to_string(),
        Data::Float(value) => number_to_string(*value),
    }
}

/// 工作表 → 二维字符串表。
///
/// 已用区域内缺失的单元格按空串处理；行宽由 `normalize_table` 补齐。
fn range_to_matrix(range: &Range<Data>) -> Vec<Vec<String>> {
    if range.is_empty() {
        return Vec::new();
    }
    range
        .rows()
        .map(|row| row.iter().map(cell_to_string).collect())
        .collect()
}

/// 读工作簿的所有工作表（按工作簿顺序），返回「工作表名 → 二维表」。
fn read_workbook_matrices(bytes: &[u8]) -> Result<Vec<WorkbookSheet>, WorkbookError> {
    let reader = open_workbook_auto_from_rs(Cursor::new(bytes.to_vec()))
        .map_err(|_| WorkbookError::ParseFailed)?;
    let mut reader: Sheets<Cursor<Vec<u8>>> = reader;
    let sheets = reader.worksheets();
    Ok(sheets
        .into_iter()
        .map(|(name, range)| (name, range_to_matrix(&range)))
        .collect())
}

/// 选工作表（spec §7.1）。
///
/// 缺省 = 第一个非空工作表（全空时取第一个）；名称 = 精确匹配；序号 = 1 起始。
fn select_sheet(
    sheets: &[WorkbookSheet],
    selector: Option<&SheetSelector>,
) -> Result<usize, WorkbookError> {
    match selector {
        None => {
            for (index, (_, matrix)) in sheets.iter().enumerate() {
                if matrix
                    .iter()
                    .any(|row| row.iter().any(|cell| !cell.is_empty()))
                {
                    return Ok(index);
                }
            }
            Ok(0)
        }
        Some(SheetSelector::Name(name)) => sheets
            .iter()
            .position(|(sheet_name, _)| sheet_name == name)
            .ok_or(WorkbookError::SheetNotFound),
        Some(SheetSelector::Index(index)) => {
            if *index == 0 || *index > sheets.len() {
                return Err(WorkbookError::SheetNotFound);
            }
            Ok(*index - 1)
        }
    }
}

/// 读取工作簿并返回规整后的二维表（未做表头处理）。
///
/// 缺省取第一个非空工作表。
pub fn parse_workbook_bytes(bytes: &[u8]) -> Result<Vec<Vec<String>>, WorkbookError> {
    let sheets = read_workbook_matrices(bytes)?;
    let index = select_sheet(&sheets, None)?;
    let matrix = sheets
        .get(index)
        .map(|(_, matrix)| matrix.clone())
        .unwrap_or_default();
    Ok(normalize_table(matrix))
}

/// 读取工作簿并返回花名册（spec §7）。
///
/// `selector` 为 `None` 时取第一个非空工作表；指定的工作表找不到时报错，不静默回退。
pub fn roster_from_workbook_bytes(
    bytes: &[u8],
    has_header: bool,
    selector: Option<&SheetSelector>,
) -> Result<Option<RosterData>, WorkbookError> {
    let sheets = read_workbook_matrices(bytes)?;
    let index = select_sheet(&sheets, selector)?;
    let matrix = sheets
        .get(index)
        .map(|(_, matrix)| matrix.clone())
        .unwrap_or_default();
    Ok(table_to_roster(matrix, has_header, RosterSource::Xlsx))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn 整数输出精确十进制() {
        assert_eq!(number_to_string(2024001.0), "2024001");
        assert_eq!(number_to_string(1000.0), "1000");
        assert_eq!(number_to_string(0.0), "0");
        assert_eq!(number_to_string(-0.0), "0");
        assert_eq!(number_to_string(123456789012345.0), "123456789012345");
        assert_eq!(number_to_string(123456789012345680.0), "123456789012345680");
        assert_eq!(number_to_string(1e21), "1000000000000000000000");
    }

    #[test]
    fn 非整数输出十五位有效数字的最短往返十进制() {
        assert_eq!(number_to_string(1.5), "1.5");
        assert_eq!(number_to_string(0.1), "0.1");
        assert_eq!(number_to_string(0.30000000000000004), "0.3");
        assert_eq!(number_to_string(1.2345678901234567), "1.23456789012346");
        // 指数记法展开成普通十进制。
        assert_eq!(number_to_string(1e-7), "0.0000001");
    }

    #[test]
    fn 非有限数值输出空串() {
        assert_eq!(number_to_string(f64::NAN), "");
        assert_eq!(number_to_string(f64::INFINITY), "");
    }

    #[test]
    fn 序列值换算修正_1900_闰年() {
        assert_eq!(excel_serial_to_string(1.0), "1900-01-01");
        assert_eq!(excel_serial_to_string(59.0), "1900-02-28");
        assert_eq!(excel_serial_to_string(60.0), "1900-02-29");
        assert_eq!(excel_serial_to_string(61.0), "1900-03-01");
        assert_eq!(excel_serial_to_string(45292.0), "2024-01-01");
        assert_eq!(excel_serial_to_string(45658.0), "2025-01-01");
    }

    #[test]
    fn 序列值带时间分量时输出日期时间() {
        assert_eq!(excel_serial_to_string(45292.5), "2024-01-01 12:00:00");
        assert_eq!(excel_serial_to_string(45292.75), "2024-01-01 18:00:00");
        assert_eq!(
            excel_serial_to_string(45292.0 + 49530.0 / 86400.0),
            "2024-01-01 13:45:30"
        );
    }

    #[test]
    fn iso_字符串规范化为日期或日期时间() {
        // 带时间分量的 ISO 串输出日期时间，秒缺省补 `00`（spec §2.1）。
        assert_eq!(
            iso_date_to_string("2024-03-01T00:00:00.000Z"),
            "2024-03-01 00:00:00"
        );
        assert_eq!(
            iso_date_to_string("2024-03-01T12:30:00.000Z"),
            "2024-03-01 12:30:00"
        );
        assert_eq!(
            iso_date_to_string("2024-03-01 12:30"),
            "2024-03-01 12:30:00"
        );
        assert_eq!(iso_date_to_string("2024-03-01"), "2024-03-01");
        assert_eq!(iso_date_to_string("不是日期"), "不是日期");
    }

    #[test]
    fn 错误值输出错误码文本() {
        assert_eq!(error_text(&CellErrorType::NA), "#N/A");
        assert_eq!(error_text(&CellErrorType::Value), "#VALUE!");
        assert_eq!(error_text(&CellErrorType::GettingData), "#ERROR");
    }

    #[test]
    fn 布尔值输出大写() {
        assert_eq!(cell_to_string(&Data::Bool(true)), "TRUE");
        assert_eq!(cell_to_string(&Data::Bool(false)), "FALSE");
    }
}
