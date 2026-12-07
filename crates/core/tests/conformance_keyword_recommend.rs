//! 关键词推荐的一致性测试：逐 `id` 断言 `spec/conformance/keyword-recommend.json`。
//!
//! 契约：`spec/keyword-policy.md` §2；TypeScript 端读同一份夹具：
//! `packages/core-ts/src/__tests__/conformance.keyword-recommend.test.ts`。
//!
//! 逐 case 全量比对返回值（含 `policy` 字段），断言处用 `// @case <id>` 标注，
//! 供 `scripts/check-parity.mjs` 统计 case 覆盖情况。

use formatname_core::keyword_policy::{KeywordPolicyInput, recommend_keywords};
use formatname_core::types::{KeywordRecommendation, RosterColumnStats};
use serde::Deserialize;

/// 夹具在编译期内联：`crates/core` 不做文件 IO（`scripts/check-boundaries.mjs` 会拦截），
/// 夹具内容变化会让 cargo 重新编译本测试。
const FIXTURE: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/keyword-recommend.json"
));

/// 夹具结构。
#[derive(Debug, Deserialize)]
struct Fixture {
    area: String,
    cases: Vec<RecommendCase>,
}

/// 一条 case。
#[derive(Debug, Deserialize)]
struct RecommendCase {
    id: String,
    input: RecommendInput,
    expected: KeywordRecommendation,
}

/// case 的输入。
#[derive(Debug, Deserialize)]
struct RecommendInput {
    stats: Vec<RosterColumnStats>,
    /// 策略可以只给部分字段：缺字段 / 非法值都回落到默认值（spec §2.1）。
    #[serde(default)]
    policy: Option<KeywordPolicyInput>,
}

/// 读夹具。
fn fixture() -> Fixture {
    serde_json::from_str(FIXTURE).expect("keyword-recommend fixture must be valid JSON")
}

/// 跑一条 case：构造输入 → 调实现 → 与 expected 逐字段比对。
fn assert_case(id: &str) {
    let fixture = fixture();
    let case = fixture
        .cases
        .iter()
        .find(|item| item.id == id)
        .unwrap_or_else(|| panic!("fixture has no case: {id}"));
    let actual = recommend_keywords(&case.input.stats, case.input.policy.as_ref());
    assert_eq!(actual, case.expected, "case {id} mismatch");
}

#[test]
fn rec_id_first() {
    // @case rec-id-first
    assert_case("rec-id-first");
}

#[test]
fn rec_name_only() {
    // @case rec-name-only
    assert_case("rec-name-only");
}

#[test]
fn rec_all_unique_columns() {
    // @case rec-all-unique-columns
    assert_case("rec-all-unique-columns");
}

#[test]
fn rec_skip_serial() {
    // @case rec-skip-serial
    assert_case("rec-skip-serial");
}

#[test]
fn rec_skip_short_numeric() {
    // @case rec-skip-short-numeric
    assert_case("rec-skip-short-numeric");
}

#[test]
fn rec_skip_date() {
    // @case rec-skip-date
    assert_case("rec-skip-date");
}

#[test]
fn rec_skip_long_text() {
    // @case rec-skip-long-text
    assert_case("rec-skip-long-text");
}

#[test]
fn rec_short_numeric_boundary() {
    // @case rec-short-numeric-boundary
    assert_case("rec-short-numeric-boundary");
}

#[test]
fn rec_long_text_boundary() {
    // @case rec-long-text-boundary
    assert_case("rec-long-text-boundary");
}

#[test]
fn rec_id_name_both() {
    // @case rec-id-name-both
    assert_case("rec-id-name-both");
}

#[test]
fn rec_english_headers() {
    // @case rec-english-headers
    assert_case("rec-english-headers");
}

#[test]
fn rec_fallback_unique() {
    // @case rec-fallback-unique
    assert_case("rec-fallback-unique");
}

#[test]
fn rec_none() {
    // @case rec-none
    assert_case("rec-none");
}

#[test]
fn rec_empty_column_ignored() {
    // @case rec-empty-column-ignored
    assert_case("rec-empty-column-ignored");
}

#[test]
fn policy_max_columns() {
    // @case policy-max-columns
    assert_case("policy-max-columns");
}

#[test]
fn policy_include_duplicates() {
    // @case policy-include-duplicates
    assert_case("policy-include-duplicates");
}

#[test]
fn policy_custom_thresholds() {
    // @case policy-custom-thresholds
    assert_case("policy-custom-thresholds");
}

#[test]
fn policy_numbering_quality() {
    // @case policy-numbering-quality
    assert_case("policy-numbering-quality");
}

#[test]
fn fixture_area_and_case_count() {
    let fixture = fixture();
    assert_eq!(fixture.area, "keyword-recommend");
    assert_eq!(fixture.cases.len(), 18);
}
