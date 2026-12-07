//! roster-xlsx 的一致性测试：读 spec/conformance/roster-xlsx.json 与二进制夹具，逐 id 断言。
//!
//! 网页端同源测试：`packages/core-ts/src/__tests__/conformance.roster-xlsx.test.ts`。
//! 两端读同一份夹具，期望值逐字相同。
//!
//! 夹具的 `input` 是 `{ fixture, hasHeader, sheet }`：
//! - `fixture` 是 `spec/fixtures/roster/<fixture>.xlsx` 或 `.xls`（不带扩展名）；
//! - `sheet` 为 `null` 表示默认取第一个**非空**工作表，字符串表示工作表名，
//!   数字表示 1 起始的序号。

use std::path::Path;
use std::sync::OnceLock;

use formatname_core::types::RosterData;
use formatname_core::xlsx::{SheetSelector, roster_from_workbook_bytes};
use serde::Deserialize;

/// 一致性夹具的单个 case。
#[derive(Debug, Deserialize)]
struct RosterXlsxCase {
    id: String,
    input: RosterXlsxInput,
    expected: Option<RosterData>,
}

/// roster-xlsx 的输入字段（spec/roster-normalization.md §10.4）。
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct RosterXlsxInput {
    fixture: String,
    has_header: bool,
    #[serde(default)]
    sheet: Option<SheetInput>,
}

/// 工作表选择：`null` = 默认，字符串 = 工作表名，数字 = 1 起始的序号。
#[derive(Debug, Deserialize)]
#[serde(untagged)]
enum SheetInput {
    Name(String),
    Index(usize),
}

/// 夹具路径：`crates/core` 的上一级是仓库根，`spec` 在根下面。
fn fixture_path(area: &str) -> std::path::PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../spec/conformance")
        .join(format!("{area}.json"))
}

/// 二进制夹具目录。
fn fixture_dir() -> std::path::PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../../spec/fixtures/roster")
}

/// 读夹具（只读一次）。
fn cases() -> &'static [RosterXlsxCase] {
    static CASES: OnceLock<Vec<RosterXlsxCase>> = OnceLock::new();
    CASES.get_or_init(|| {
        let raw = std::fs::read_to_string(fixture_path("roster-xlsx")).expect("读取夹具失败");
        let value: serde_json::Value = serde_json::from_str(&raw).expect("解析夹具失败");
        let items = value
            .get("cases")
            .and_then(serde_json::Value::as_array)
            .expect("夹具缺少 cases");
        items
            .iter()
            .map(|item| serde_json::from_value(item.clone()).expect("解析 case 失败"))
            .collect()
    })
}

/// 夹具文件可能是 `.xlsx` 或 `.xls`，按存在性挑选。
fn fixture_bytes(name: &str) -> Vec<u8> {
    for extension in ["xlsx", "xls"] {
        let path = fixture_dir().join(format!("{name}.{extension}"));
        if path.exists() {
            return std::fs::read(&path).expect("读取二进制夹具失败");
        }
    }
    panic!("找不到花名册夹具：{name}");
}

/// 跑一个 case：构造输入 → 调实现 → 与 expected 比对。
fn assert_case(id: &str) {
    let case = cases()
        .iter()
        .find(|case| case.id == id)
        .unwrap_or_else(|| panic!("夹具里没有 case：{id}"));

    let selector = match case.input.sheet.as_ref() {
        None => None,
        Some(SheetInput::Name(name)) => Some(SheetSelector::Name(name.clone())),
        Some(SheetInput::Index(index)) => Some(SheetSelector::Index(*index)),
    };

    let bytes = fixture_bytes(&case.input.fixture);
    let actual = roster_from_workbook_bytes(&bytes, case.input.has_header, selector.as_ref())
        .expect("解析工作簿失败");
    assert_eq!(actual, case.expected, "case {id}");
}

/// 逐个 case 生成测试函数；`// @case` 注释供 scripts/check-parity.mjs 统计覆盖。
macro_rules! roster_xlsx_cases {
    ($($fn_name:ident => $case_id:literal),* $(,)?) => {
        $(
            #[test]
            fn $fn_name() {
                assert_case($case_id);
            }
        )*
    };
}

roster_xlsx_cases! {
    // @case xlsx-basic
    xlsx_basic => "xlsx-basic",
    // @case xlsx-leading-zero-text
    xlsx_leading_zero_text => "xlsx-leading-zero-text",
    // @case xlsx-number-format-000
    xlsx_number_format_000 => "xlsx-number-format-000",
    // @case xlsx-float
    xlsx_float => "xlsx-float",
    // @case xlsx-big-int
    xlsx_big_int => "xlsx-big-int",
    // @case xlsx-date
    xlsx_date => "xlsx-date",
    // @case xlsx-datetime
    xlsx_datetime => "xlsx-datetime",
    // @case xlsx-date-1900-leap
    xlsx_date_1900_leap => "xlsx-date-1900-leap",
    // @case xlsx-bool
    xlsx_bool => "xlsx-bool",
    // @case xlsx-error
    xlsx_error => "xlsx-error",
    // @case xlsx-formula-cached
    xlsx_formula_cached => "xlsx-formula-cached",
    // @case xlsx-empty-cells
    xlsx_empty_cells => "xlsx-empty-cells",
    // @case xlsx-trailing-empty-columns
    xlsx_trailing_empty_columns => "xlsx-trailing-empty-columns",
    // @case xlsx-merged-cells
    xlsx_merged_cells => "xlsx-merged-cells",
    // @case xlsx-multi-sheet
    xlsx_multi_sheet => "xlsx-multi-sheet",
    // @case xlsx-sheet-select
    xlsx_sheet_select => "xlsx-sheet-select",
    // @case xls-legacy
    xls_legacy => "xls-legacy",
    // @case xlsx-header-only
    xlsx_header_only => "xlsx-header-only",
    // @case xlsx-empty
    xlsx_empty => "xlsx-empty",
    // @case xlsx-sheet-index
    xlsx_sheet_index => "xlsx-sheet-index",
}

/// 二进制夹具自带的期望值（spec/roster-normalization.md §10.5）：默认工作表行为。
#[derive(Debug, Deserialize, PartialEq)]
struct ExpectedRoster {
    headers: Vec<String>,
    rows: Vec<Vec<String>>,
}

/// 每个二进制夹具都配一个 `<name>.expected.json`，这里逐个核对默认行为。
///
/// 这是独立于 `spec/conformance/roster-xlsx.json` 的第二份期望来源。
#[test]
fn 二进制夹具与自带的期望值一致() {
    let entries = std::fs::read_dir(fixture_dir()).expect("读取夹具目录失败");
    let mut checked = 0usize;

    for entry in entries {
        let path = entry.expect("读取目录项失败").path();
        if path.extension().and_then(|ext| ext.to_str()) != Some("json") {
            continue;
        }
        let stem = path
            .file_stem()
            .and_then(|stem| stem.to_str())
            .expect("夹具名非法");
        let Some(name) = stem.strip_suffix(".expected") else {
            continue;
        };

        let raw = std::fs::read_to_string(&path).expect("读取期望值失败");
        let expected: Option<ExpectedRoster> = serde_json::from_str(&raw).expect("解析期望值失败");

        let bytes = fixture_bytes(name);
        let actual = roster_from_workbook_bytes(&bytes, true, None)
            .expect("解析工作簿失败")
            .map(|roster| ExpectedRoster {
                headers: roster.headers,
                rows: roster.rows,
            });

        assert_eq!(actual, expected, "fixture {name}");
        checked += 1;
    }

    assert!(checked > 0, "没有找到任何二进制夹具");
}
