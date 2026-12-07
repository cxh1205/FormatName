//! roster-text 的一致性测试：读 spec/conformance/roster-text.json，逐 id 断言。
//!
//! 网页端同源测试：`packages/core-ts/src/__tests__/conformance.roster-text.test.ts`。
//! 两端读同一份夹具，期望值逐字相同。

use std::path::Path;
use std::sync::OnceLock;

use formatname_core::roster::{detect_delimiter, parse_delimited_text, table_to_roster};
use formatname_core::types::{RosterData, RosterSource};
use serde::Deserialize;

/// 一致性夹具的单个 case。
#[derive(Debug, Deserialize)]
struct RosterTextCase {
    id: String,
    input: RosterTextInput,
    expected: Option<RosterData>,
}

/// roster-text 的输入字段（spec/roster-normalization.md §10.2）。
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct RosterTextInput {
    #[serde(default)]
    file_name: Option<String>,
    text: String,
    #[serde(default)]
    delimiter: Option<String>,
    has_header: bool,
}

/// 夹具路径：`crates/core` 的上一级是仓库根，`spec` 在根下面。
fn fixture_path(area: &str) -> std::path::PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../spec/conformance")
        .join(format!("{area}.json"))
}

/// 读夹具（只读一次）。
fn cases() -> &'static [RosterTextCase] {
    static CASES: OnceLock<Vec<RosterTextCase>> = OnceLock::new();
    CASES.get_or_init(|| {
        let raw = std::fs::read_to_string(fixture_path("roster-text")).expect("读取夹具失败");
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

/// 按文件扩展名判定来源（spec/roster-normalization.md §8.1）。
fn source_of(file_name: Option<&str>) -> RosterSource {
    match file_name {
        Some(name) if name.to_lowercase().ends_with(".csv") => RosterSource::Csv,
        _ => RosterSource::ClipboardText,
    }
}

/// 跑一个 case：构造输入 → 调实现 → 与 expected 比对。
fn assert_case(id: &str) {
    let case = cases()
        .iter()
        .find(|case| case.id == id)
        .unwrap_or_else(|| panic!("夹具里没有 case：{id}"));

    // `delimiter` 为 null / 缺省时自动探测，非空字符串是强制分隔符（spec §4.4）。
    let delimiter = match case.input.delimiter.as_deref() {
        Some(text) => text.chars().next().unwrap_or('\t'),
        None => detect_delimiter(&case.input.text),
    };

    let matrix = parse_delimited_text(&case.input.text, delimiter);
    let actual = table_to_roster(
        matrix,
        case.input.has_header,
        source_of(case.input.file_name.as_deref()),
    );
    assert_eq!(actual, case.expected, "case {id}");
}

/// 逐个 case 生成测试函数；`// @case` 注释供 scripts/check-parity.mjs 统计覆盖。
macro_rules! roster_text_cases {
    ($($fn_name:ident => $case_id:literal),* $(,)?) => {
        $(
            #[test]
            fn $fn_name() {
                assert_case($case_id);
            }
        )*
    };
}

roster_text_cases! {
    // @case csv-basic
    csv_basic => "csv-basic",
    // @case tsv-basic
    tsv_basic => "tsv-basic",
    // @case semicolon
    semicolon => "semicolon",
    // @case pipe
    pipe => "pipe",
    // @case delimiter-tie
    delimiter_tie => "delimiter-tie",
    // @case quoted-fields
    quoted_fields => "quoted-fields",
    // @case quoted-newline
    quoted_newline => "quoted-newline",
    // @case crlf
    crlf => "crlf",
    // @case bom
    bom => "bom",
    // @case blank-lines
    blank_lines => "blank-lines",
    // @case trailing-empty-columns
    trailing_empty_columns => "trailing-empty-columns",
    // @case ragged-rows
    ragged_rows => "ragged-rows",
    // @case empty-input
    empty_input => "empty-input",
    // @case header-only
    header_only => "header-only",
    // @case no-header
    no_header => "no-header",
    // @case dup-headers
    dup_headers => "dup-headers",
    // @case blank-header
    blank_header => "blank-header",
    // @case zero-width
    zero_width => "zero-width",
    // @case delimiter-override
    delimiter_override => "delimiter-override",
    // @case text-blank-only
    text_blank_only => "text-blank-only",
    // @case text-quoted-crlf
    text_quoted_crlf => "text-quoted-crlf",
}
