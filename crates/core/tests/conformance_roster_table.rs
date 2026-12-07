//! roster-table 的一致性测试：读 spec/conformance/roster-table.json，逐 id 断言。
//!
//! 网页端同源测试：`packages/core-ts/src/__tests__/conformance.roster-table.test.ts`。
//! 两端读同一份夹具，期望值逐字相同。

use std::path::Path;
use std::sync::OnceLock;

use formatname_core::roster::roster_from_matrix;
use formatname_core::types::{RosterData, RosterSource};
use serde::Deserialize;

/// 一致性夹具的单个 case。
#[derive(Debug, Deserialize)]
struct RosterTableCase {
    id: String,
    input: RosterTableInput,
    expected: Option<RosterData>,
}

/// roster-table 的输入字段（spec/roster-normalization.md §10.3）。
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct RosterTableInput {
    matrix: Vec<Vec<String>>,
    has_header: bool,
    source: RosterSource,
}

/// 夹具路径：`crates/core` 的上一级是仓库根，`spec` 在根下面。
fn fixture_path(area: &str) -> std::path::PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../spec/conformance")
        .join(format!("{area}.json"))
}

/// 读夹具（只读一次）。
fn cases() -> &'static [RosterTableCase] {
    static CASES: OnceLock<Vec<RosterTableCase>> = OnceLock::new();
    CASES.get_or_init(|| {
        let raw = std::fs::read_to_string(fixture_path("roster-table")).expect("读取夹具失败");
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

/// 跑一个 case：构造输入 → 调实现 → 与 expected 比对。
fn assert_case(id: &str) {
    let case = cases()
        .iter()
        .find(|case| case.id == id)
        .unwrap_or_else(|| panic!("夹具里没有 case：{id}"));

    let actual = roster_from_matrix(
        case.input.matrix.clone(),
        case.input.has_header,
        case.input.source,
    );
    assert_eq!(actual, case.expected, "case {id}");
}

/// 逐个 case 生成测试函数；`// @case` 注释供 scripts/check-parity.mjs 统计覆盖。
macro_rules! roster_table_cases {
    ($($fn_name:ident => $case_id:literal),* $(,)?) => {
        $(
            #[test]
            fn $fn_name() {
                assert_case($case_id);
            }
        )*
    };
}

roster_table_cases! {
    // @case table-basic
    table_basic => "table-basic",
    // @case table-no-header
    table_no_header => "table-no-header",
    // @case table-ragged
    table_ragged => "table-ragged",
    // @case table-trailing-empty
    table_trailing_empty => "table-trailing-empty",
    // @case table-all-empty
    table_all_empty => "table-all-empty",
    // @case table-dup-headers
    table_dup_headers => "table-dup-headers",
    // @case table-header-only
    table_header_only => "table-header-only",
}
