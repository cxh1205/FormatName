//! keywords-stats 的一致性测试：逐 `id` 断言 `spec/conformance/keywords-stats.json`。
//!
//! 契约：`spec/keyword-policy.md` §1；TypeScript 端读同一份夹具：
//! `packages/core-ts/src/__tests__/conformance.keywords-stats.test.ts`。
//!
//! 断言处用 `// @case <id>` 标注，供 `scripts/check-parity.mjs` 统计 case 覆盖情况。

use formatname_core::keywords::column_stats;
use formatname_core::types::{RosterColumnStats, RosterData, RosterSource};
use serde::Deserialize;

/// 夹具在编译期内联：`crates/core` 不做文件 IO（`scripts/check-boundaries.mjs` 会拦截），
/// 夹具内容变化会让 cargo 重新编译本测试。
const FIXTURE: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/keywords-stats.json"
));

/// 夹具结构。
#[derive(Debug, Deserialize)]
struct Fixture {
    area: String,
    cases: Vec<StatsCase>,
}

/// 一条 case。
#[derive(Debug, Deserialize)]
struct StatsCase {
    id: String,
    input: StatsInput,
    expected: Vec<RosterColumnStats>,
}

/// case 的输入。
#[derive(Debug, Deserialize)]
struct StatsInput {
    headers: Vec<String>,
    rows: Vec<Vec<String>>,
}

/// 读夹具。
fn fixture() -> Fixture {
    serde_json::from_str(FIXTURE).expect("keywords-stats fixture must be valid JSON")
}

/// 跑一条 case：构造输入 → 调实现 → 与 expected 逐字段比对。
fn assert_case(id: &str) {
    let fixture = fixture();
    let case = fixture
        .cases
        .iter()
        .find(|item| item.id == id)
        .unwrap_or_else(|| panic!("fixture has no case: {id}"));
    let roster = RosterData {
        headers: case.input.headers.clone(),
        rows: case.input.rows.clone(),
        source: RosterSource::Csv,
    };
    let actual = column_stats(&roster);
    assert_eq!(actual, case.expected, "case {id} mismatch");
}

#[test]
fn stats_basic() {
    // @case stats-basic
    assert_case("stats-basic");
}

#[test]
fn stats_empty_column() {
    // @case stats-empty-column
    assert_case("stats-empty-column");
}

#[test]
fn stats_numeric() {
    // @case stats-numeric
    assert_case("stats-numeric");
}

#[test]
fn stats_mixed_numeric() {
    // @case stats-mixed-numeric
    assert_case("stats-mixed-numeric");
}

#[test]
fn stats_maxlength_codepoints() {
    // @case stats-maxlength-codepoints
    assert_case("stats-maxlength-codepoints");
}

#[test]
fn stats_whitespace_only() {
    // @case stats-whitespace-only
    assert_case("stats-whitespace-only");
}

#[test]
fn fixture_area_and_case_count() {
    let fixture = fixture();
    assert_eq!(fixture.area, "keywords-stats");
    assert_eq!(fixture.cases.len(), 6);
}
