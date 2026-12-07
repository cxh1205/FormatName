//! matching 的一致性测试：读 `spec/conformance/matching.json`，逐 id 断言。
//!
//! 网页端读同一份夹具：`packages/core-ts/src/__tests__/conformance.matching.test.ts`。
//! 规则来源：`spec/matching.md`。

use std::sync::OnceLock;

use formatname_core::matching::match_files;
use formatname_core::types::{FormatSegment, MatchResult, RosterData};
use serde::Deserialize;

/// 夹具内容（编译期内联：`crates/core` 不做文件 IO，见 `scripts/check-boundaries.mjs`）。
const FIXTURE_JSON: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/matching.json"
));

/// 夹具里的一条 case。
#[derive(Debug, Deserialize)]
struct MatchingCase {
    id: String,
    input: MatchingInput,
    /// 期望结果直接反序列化成 Rust 的 `MatchResult`。
    expected: Vec<MatchResult>,
}

/// case 的输入。
#[derive(Debug, Deserialize)]
struct MatchingInput {
    entries: Vec<String>,
    roster: Option<RosterData>,
    keywords: Vec<String>,
    segments: Vec<FormatSegment>,
}

/// 夹具文件。
#[derive(Debug, Deserialize)]
struct MatchingFixture {
    area: String,
    cases: Vec<MatchingCase>,
}

fn fixture() -> &'static MatchingFixture {
    static FIXTURE: OnceLock<MatchingFixture> = OnceLock::new();
    FIXTURE.get_or_init(|| serde_json::from_str(FIXTURE_JSON).expect("parse matching.json"))
}

/// 按 id 取一条 case。
fn case_by_id(id: &str) -> &'static MatchingCase {
    fixture()
        .cases
        .iter()
        .find(|item| item.id == id)
        .unwrap_or_else(|| panic!("unknown case id: {id}"))
}

/// 跑一条 case 并与期望结果逐项比对。
fn assert_case(id: &str) {
    let case = case_by_id(id);
    let actual = match_files(
        &case.input.entries,
        case.input.roster.as_ref(),
        &case.input.keywords,
        &case.input.segments,
    );
    assert_eq!(actual, case.expected, "case {id}");
}

#[test]
fn area_is_matching() {
    assert_eq!(fixture().area, "matching");
}

#[test]
fn match_exact_name() {
    // @case match-exact-name
    assert_case("match-exact-name");
}

#[test]
fn match_id_in_name() {
    // @case match-id-in-name
    assert_case("match-id-in-name");
}

#[test]
fn match_case_insensitive() {
    // @case match-case-insensitive
    assert_case("match-case-insensitive");
}

#[test]
fn match_separator_insensitive() {
    // @case match-separator-insensitive
    assert_case("match-separator-insensitive");
}

#[test]
fn match_fullwidth() {
    // @case match-fullwidth
    assert_case("match-fullwidth");
}

#[test]
fn match_numeric_boundary() {
    // @case match-numeric-boundary
    assert_case("match-numeric-boundary");
}

#[test]
fn match_numeric_boundary_edge() {
    // @case match-numeric-boundary-edge
    assert_case("match-numeric-boundary-edge");
}

#[test]
fn match_extension_ignored() {
    // @case match-extension-ignored
    assert_case("match-extension-ignored");
}

#[test]
fn match_priority() {
    // @case match-priority
    assert_case("match-priority");
}

#[test]
fn match_count_beats_priority() {
    // @case match-count-beats-priority
    assert_case("match-count-beats-priority");
}

#[test]
fn match_duplicate_candidates() {
    // @case match-duplicate-candidates
    assert_case("match-duplicate-candidates");
}

#[test]
fn match_cross_file_conflict() {
    // @case match-cross-file-conflict
    assert_case("match-cross-file-conflict");
}

#[test]
fn match_unmatched() {
    // @case match-unmatched
    assert_case("match-unmatched");
}

#[test]
fn match_empty_keywords() {
    // @case match-empty-keywords
    assert_case("match-empty-keywords");
}

#[test]
fn match_null_roster() {
    // @case match-null-roster
    assert_case("match-null-roster");
}

#[test]
fn match_unknown_keyword() {
    // @case match-unknown-keyword
    assert_case("match-unknown-keyword");
}

#[test]
fn match_empty_value() {
    // @case match-empty-value
    assert_case("match-empty-value");
}

#[test]
fn match_whitespace_in_value() {
    // @case match-whitespace-in-value
    assert_case("match-whitespace-in-value");
}

#[test]
fn match_emoji_name() {
    // @case match-emoji-name
    assert_case("match-emoji-name");
}

#[test]
fn match_new_name_generated() {
    // @case match-new-name-generated
    assert_case("match-new-name-generated");
}

#[test]
fn match_keyword_not_in_roster_mixed() {
    // @case match-keyword-not-in-roster-mixed
    assert_case("match-keyword-not-in-roster-mixed");
}

#[test]
fn match_fullwidth_digits_not_folded() {
    // @case match-fullwidth-digits-not-folded
    assert_case("match-fullwidth-digits-not-folded");
}

#[test]
fn match_new_name_truncate_codepoints() {
    // @case match-new-name-truncate-codepoints
    assert_case("match-new-name-truncate-codepoints");
}

#[test]
fn match_value_contains_separator() {
    // @case match-value-contains-separator
    assert_case("match-value-contains-separator");
}

#[test]
fn match_numeric_boundary_multi_keyword() {
    // @case match-numeric-boundary-multi-keyword
    assert_case("match-numeric-boundary-multi-keyword");
}
