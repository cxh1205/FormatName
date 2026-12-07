//! naming 的一致性测试：读 `spec/conformance/naming.json`，逐 id 断言。
//!
//! 网页端读同一份夹具：`packages/core-ts/src/__tests__/conformance.naming.test.ts`。
//! 规则来源：`spec/naming-and-plan.md` §2–§4、§9.1。

use std::collections::BTreeMap;
use std::sync::OnceLock;

use formatname_core::naming::{build_name_previews, build_new_name, sanitize_file_name};
use formatname_core::types::{FormatSegment, RosterData};
use serde::Deserialize;

/// 夹具内容（编译期内联：`crates/core` 不做文件 IO，见 `scripts/check-boundaries.mjs`）。
const FIXTURE_JSON: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/naming.json"
));

/// 夹具里的一条 case。
#[derive(Debug, Deserialize)]
struct NamingCase {
    id: String,
    input: NamingInput,
    expected: NamingExpected,
}

/// case 的输入：三种形态（`name` / `roster` / `segments+values`）。
#[derive(Debug, Deserialize)]
struct NamingInput {
    name: Option<String>,
    segments: Option<Vec<FormatSegment>>,
    values: Option<BTreeMap<String, String>>,
    roster: Option<RosterData>,
    limit: Option<usize>,
}

/// 期望结果。
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct NamingExpected {
    new_name: String,
    #[serde(default)]
    duplicate_groups: Option<usize>,
}

/// 实际结果（与期望同形）。
#[derive(Debug, PartialEq)]
struct NamingActual {
    new_name: String,
    duplicate_groups: Option<usize>,
}

/// 夹具文件。
#[derive(Debug, Deserialize)]
struct NamingFixture {
    area: String,
    cases: Vec<NamingCase>,
}

fn fixture() -> &'static NamingFixture {
    static FIXTURE: OnceLock<NamingFixture> = OnceLock::new();
    FIXTURE.get_or_init(|| serde_json::from_str(FIXTURE_JSON).expect("parse naming.json"))
}

/// 按 id 取一条 case。
fn case_by_id(id: &str) -> &'static NamingCase {
    fixture()
        .cases
        .iter()
        .find(|item| item.id == id)
        .unwrap_or_else(|| panic!("unknown case id: {id}"))
}

/// 按输入形态分派到对应的实现（顺序与 `spec/naming-and-plan.md` §9.1 一致）。
fn run(case: &NamingCase) -> NamingActual {
    let input = &case.input;
    if let Some(name) = &input.name {
        // 形态一：直接清洗一个文件名主体。
        return NamingActual {
            new_name: sanitize_file_name(name),
            duplicate_groups: None,
        };
    }
    if let Some(roster) = &input.roster {
        // 形态二：预览（重名统计基于全部行）。
        let previews = build_name_previews(
            roster,
            input.segments.as_deref().unwrap_or_default(),
            input.limit.unwrap_or(8),
        );
        return NamingActual {
            new_name: previews
                .rows
                .first()
                .map(|row| row.new_name.clone())
                .unwrap_or_default(),
            duplicate_groups: Some(previews.duplicate_groups),
        };
    }
    // 形态三：按格式拼出新名。
    let empty_values = BTreeMap::new();
    NamingActual {
        new_name: build_new_name(
            input.segments.as_deref().unwrap_or_default(),
            input.values.as_ref().unwrap_or(&empty_values),
        ),
        duplicate_groups: None,
    }
}

/// 跑一条 case 并与期望结果比对。
fn assert_case(id: &str) {
    let case = case_by_id(id);
    let actual = run(case);
    assert_eq!(
        actual.new_name, case.expected.new_name,
        "case {id}: newName"
    );
    assert_eq!(
        actual.duplicate_groups, case.expected.duplicate_groups,
        "case {id}: duplicateGroups"
    );
}

#[test]
fn area_is_naming() {
    assert_eq!(fixture().area, "naming");
}

#[test]
fn name_basic() {
    // @case name-basic
    assert_case("name-basic");
}

#[test]
fn name_trailing_separator() {
    // @case name-trailing-separator
    assert_case("name-trailing-separator");
}

#[test]
fn name_missing_field() {
    // @case name-missing-field
    assert_case("name-missing-field");
}

#[test]
fn name_illegal_chars() {
    // @case name-illegal-chars
    assert_case("name-illegal-chars");
}

#[test]
fn name_whitespace_collapse() {
    // @case name-whitespace-collapse
    assert_case("name-whitespace-collapse");
}

#[test]
fn name_trim_dots() {
    // @case name-trim-dots
    assert_case("name-trim-dots");
}

#[test]
fn name_truncate_120_codepoints() {
    // @case name-truncate-120-codepoints
    assert_case("name-truncate-120-codepoints");
}

#[test]
fn name_empty_result() {
    // @case name-empty-result
    assert_case("name-empty-result");
}

#[test]
fn name_preview_duplicates() {
    // @case name-preview-duplicates
    assert_case("name-preview-duplicates");
}

#[test]
fn name_field_trim() {
    // @case name-field-trim
    assert_case("name-field-trim");
}

#[test]
fn name_no_segments() {
    // @case name-no-segments
    assert_case("name-no-segments");
}
