//! plan 的一致性测试：读 `spec/conformance/plan.json`，逐 id 断言。
//!
//! 网页端读同一份夹具：`packages/core-ts/src/__tests__/conformance.plan.test.ts`。
//! 规则来源：`spec/naming-and-plan.md` §5–§8、§9.2。

use std::sync::OnceLock;

use formatname_core::rename_plan::build_rename_plan;
use formatname_core::types::{
    ConflictPolicy, FormatSegment, MappingPair, PlanProblem, RenamePair, RosterData,
};
use serde::Deserialize;

/// 夹具内容（编译期内联：`crates/core` 不做文件 IO，见 `scripts/check-boundaries.mjs`）。
const FIXTURE_JSON: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/plan.json"
));

/// 夹具里的一条 case。
#[derive(Debug, Deserialize)]
struct PlanCase {
    id: String,
    input: PlanInput,
    expected: PlanExpected,
}

/// case 的输入。
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct PlanInput {
    entries: Vec<String>,
    mappings: Vec<MappingPair>,
    roster: Option<RosterData>,
    segments: Vec<FormatSegment>,
    /// 省略时按默认 `suffix` 处理。
    #[serde(default)]
    on_conflict: Option<ConflictPolicy>,
}

/// 期望结果。
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct PlanExpected {
    pairs: Vec<RenamePair>,
    problems: Vec<PlanProblem>,
    duplicate_count: usize,
}

/// 夹具文件。
#[derive(Debug, Deserialize)]
struct PlanFixture {
    area: String,
    cases: Vec<PlanCase>,
}

fn fixture() -> &'static PlanFixture {
    static FIXTURE: OnceLock<PlanFixture> = OnceLock::new();
    FIXTURE.get_or_init(|| serde_json::from_str(FIXTURE_JSON).expect("parse plan.json"))
}

/// 按 id 取一条 case。
fn case_by_id(id: &str) -> &'static PlanCase {
    fixture()
        .cases
        .iter()
        .find(|item| item.id == id)
        .unwrap_or_else(|| panic!("unknown case id: {id}"))
}

/// 跑一条 case 并与期望结果比对（`pairs` / `problems` 含顺序）。
fn assert_case(id: &str) {
    let case = case_by_id(id);
    let result = build_rename_plan(
        &case.input.entries,
        &case.input.mappings,
        case.input.roster.as_ref(),
        &case.input.segments,
        case.input.on_conflict.unwrap_or(ConflictPolicy::Suffix),
    );
    assert_eq!(result.pairs, case.expected.pairs, "case {id}: pairs");
    assert_eq!(
        result.problems, case.expected.problems,
        "case {id}: problems"
    );
    assert_eq!(
        result.duplicate_count, case.expected.duplicate_count,
        "case {id}: duplicateCount"
    );
}

#[test]
fn area_is_plan() {
    assert_eq!(fixture().area, "plan");
}

#[test]
fn plan_basic() {
    // @case plan-basic
    assert_case("plan-basic");
}

#[test]
fn plan_unmapped() {
    // @case plan-unmapped
    assert_case("plan-unmapped");
}

#[test]
fn plan_empty_target() {
    // @case plan-empty-target
    assert_case("plan-empty-target");
}

#[test]
fn plan_same_name() {
    // @case plan-same-name
    assert_case("plan-same-name");
}

#[test]
fn plan_duplicate_suffix() {
    // @case plan-duplicate-suffix
    assert_case("plan-duplicate-suffix");
}

#[test]
fn plan_suffix_with_extension() {
    // @case plan-suffix-with-extension
    assert_case("plan-suffix-with-extension");
}

#[test]
fn plan_suffix_no_extension() {
    // @case plan-suffix-no-extension
    assert_case("plan-suffix-no-extension");
}

#[test]
fn plan_case_insensitive_collision() {
    // @case plan-case-insensitive-collision
    assert_case("plan-case-insensitive-collision");
}

#[test]
fn plan_collision_with_unchanged_file() {
    // @case plan-collision-with-unchanged-file
    assert_case("plan-collision-with-unchanged-file");
}

#[test]
fn plan_swap() {
    // @case plan-swap
    assert_case("plan-swap");
}

#[test]
fn plan_custom_name() {
    // @case plan-custom-name
    assert_case("plan-custom-name");
}

#[test]
fn plan_custom_illegal() {
    // @case plan-custom-illegal
    assert_case("plan-custom-illegal");
}

#[test]
fn plan_long_base() {
    // @case plan-long-base
    assert_case("plan-long-base");
}

#[test]
fn plan_order() {
    // @case plan-order
    assert_case("plan-order");
}

#[test]
fn plan_conflict_skip() {
    // @case plan-conflict-skip
    assert_case("plan-conflict-skip");
}

#[test]
fn plan_conflict_fail() {
    // @case plan-conflict-fail
    assert_case("plan-conflict-fail");
}

#[test]
fn plan_duplicate_count() {
    // @case plan-duplicate-count
    assert_case("plan-duplicate-count");
}

#[test]
fn plan_default_conflict_suffix() {
    // @case plan-default-conflict-suffix
    assert_case("plan-default-conflict-suffix");
}

#[test]
fn plan_custom_priority() {
    // @case plan-custom-priority
    assert_case("plan-custom-priority");
}

#[test]
fn plan_mixed_problems() {
    // @case plan-mixed-problems
    assert_case("plan-mixed-problems");
}

#[test]
fn plan_skip_unchanged_collision() {
    // @case plan-skip-unchanged-collision
    assert_case("plan-skip-unchanged-collision");
}
