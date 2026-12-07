//! 六步工作流规则一致性测试。
//!
//! 夹具：`spec/conformance/workflow-rules.json`（18 个 case，id 清单见 spec/workflow-rules.md §11.2）。
//! 契约：`spec/workflow-rules.md`（唯一权威）。
//!
//! 逐 case **全量**比对返回值：
//! - eval 类比对完整 `WorkflowEvaluation`（四个字段写全）；
//! - reset 类比对完整 `WorkflowState`（或 `null`）。
//!
//! 断言处用 `// @case <id>` 标注，供 `scripts/check-parity.mjs` 统计 case 覆盖情况。

use std::sync::OnceLock;

use formatname_core::types::{
    FileSourceState, FormatSegment, RosterData, WorkflowEvaluation, WorkflowState,
};
use formatname_core::workflow_rules::{
    advance_block_reason, clamp_step_to_data, evaluate, furthest_reachable_step,
    reset_after_file_source_change, reset_after_format_change, reset_after_keyword_change,
    reset_after_roster_change,
};
use serde::Deserialize;
use serde_json::Value;

/// 夹具文件（编译期内联，运行时零文件 IO；与网页端读同一份 JSON）。
///
/// 路径 = `crates/core` + `/../../spec/conformance/workflow-rules.json`，
/// 与 spec §11.1 约定的夹具位置一致。
const FIXTURE_JSON: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/workflow-rules.json"
));

/// 本文件断言覆盖的 case id（与下面的测试函数一一对应）。
const COVERED_CASE_IDS: &[&str] = &[
    "eval-step1-no-roster",
    "eval-step2-no-keyword",
    "eval-step3-no-field",
    "eval-step4-no-files-folder",
    "eval-step4-no-files-pasted",
    "eval-step5-unmapped",
    "eval-step6-always-null",
    "eval-furthest-reachable",
    "eval-clamp",
    "reset-roster-changed",
    "reset-roster-same-fingerprint",
    "reset-roster-keeps-filesource",
    "reset-keyword-clears-format-keeps-mappings",
    "reset-format-keeps-files-and-mappings",
    "reset-filesource-clears-mappings",
    "reset-no-forward",
    "rules-all-mapped-custom-name",
    "reset-roster-from-step1-goes-step2",
];

/// 夹具里的一条 case。
#[derive(Debug, Deserialize)]
struct Fixture {
    area: String,
    cases: Vec<Case>,
}

/// 一条 case。
#[derive(Debug, Deserialize)]
struct Case {
    id: String,
    input: Input,
    /// eval 类：完整 `WorkflowEvaluation`；reset 类：完整 `WorkflowState` 或 `null`。
    expected: Value,
}

/// case 的输入。
///
/// **操作类型由这里出现的可选字段唯一确定**（一次 case 只做一次重置）。
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct Input {
    state: WorkflowState,
    /// 出现它 → `reset_after_roster_change`
    #[serde(default)]
    next_roster: Option<RosterData>,
    /// 出现它 → `reset_after_keyword_change`
    #[serde(default)]
    keywords: Option<Vec<String>>,
    /// 出现它 → `reset_after_format_change`
    #[serde(default)]
    segments: Option<Vec<FormatSegment>>,
    /// 出现它 → `reset_after_file_source_change`
    #[serde(default)]
    file_source: Option<FileSourceState>,
}

/// 读夹具（整份读一次）。
fn fixture() -> &'static Fixture {
    static FIXTURE: OnceLock<Fixture> = OnceLock::new();
    FIXTURE.get_or_init(|| {
        serde_json::from_str(FIXTURE_JSON).unwrap_or_else(|error| panic!("解析夹具失败：{error}"))
    })
}

/// 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。
fn case(id: &str) -> &'static Case {
    fixture()
        .cases
        .iter()
        .find(|item| item.id == id)
        .unwrap_or_else(|| panic!("夹具里没有 case：{id}"))
}

/// 取 case 里的花名册；夹具里没有就是数据错误。
fn next_roster_of(id: &str) -> &'static RosterData {
    case(id)
        .input
        .next_roster
        .as_ref()
        .unwrap_or_else(|| panic!("夹具里缺少 nextRoster：{id}"))
}

/// 取 case 里的关键词；夹具里没有就是数据错误。
fn keywords_of(id: &str) -> &'static [String] {
    case(id)
        .input
        .keywords
        .as_deref()
        .unwrap_or_else(|| panic!("夹具里缺少 keywords：{id}"))
}

/// 取 case 里的格式段；夹具里没有就是数据错误。
fn segments_of(id: &str) -> &'static [FormatSegment] {
    case(id)
        .input
        .segments
        .as_deref()
        .unwrap_or_else(|| panic!("夹具里缺少 segments：{id}"))
}

/// 取 case 里的文件来源；夹具里没有就是数据错误。
fn file_source_of(id: &str) -> &'static FileSourceState {
    case(id)
        .input
        .file_source
        .as_ref()
        .unwrap_or_else(|| panic!("夹具里缺少 fileSource：{id}"))
}

/// 把 case 的 `expected` 反序列化成完整 `WorkflowEvaluation`。
fn expected_evaluation(id: &str) -> WorkflowEvaluation {
    serde_json::from_value(case(id).expected.clone())
        .unwrap_or_else(|error| panic!("解析期望的 WorkflowEvaluation 失败：{id}：{error}"))
}

/// 把 case 的 `expected` 反序列化成完整 `WorkflowState`（`null` → `None`）。
fn expected_state(id: &str) -> Option<WorkflowState> {
    serde_json::from_value(case(id).expected.clone())
        .unwrap_or_else(|error| panic!("解析期望的 WorkflowState 失败：{id}：{error}"))
}

/// 夹具 area 名。
#[test]
fn fixture_area_is_workflow_rules() {
    assert_eq!(fixture().area, "workflow-rules");
}

#[test]
fn eval_step1_no_roster() {
    let item = case("eval-step1-no-roster");
    // @case eval-step1-no-roster
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-step1-no-roster")
    );
}

#[test]
fn eval_step2_no_keyword() {
    let item = case("eval-step2-no-keyword");
    // @case eval-step2-no-keyword
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-step2-no-keyword")
    );
}

#[test]
fn eval_step3_no_field() {
    let item = case("eval-step3-no-field");
    // @case eval-step3-no-field
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-step3-no-field")
    );
}

#[test]
fn eval_step4_no_files_folder() {
    let item = case("eval-step4-no-files-folder");
    // @case eval-step4-no-files-folder
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-step4-no-files-folder")
    );
}

#[test]
fn eval_step4_no_files_pasted() {
    let item = case("eval-step4-no-files-pasted");
    // @case eval-step4-no-files-pasted
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-step4-no-files-pasted")
    );
}

#[test]
fn eval_step5_unmapped() {
    let item = case("eval-step5-unmapped");
    // @case eval-step5-unmapped
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-step5-unmapped")
    );
}

#[test]
fn eval_step6_always_null() {
    let item = case("eval-step6-always-null");
    // @case eval-step6-always-null
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-step6-always-null")
    );
}

#[test]
fn eval_furthest_reachable() {
    let item = case("eval-furthest-reachable");
    // @case eval-furthest-reachable
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-furthest-reachable")
    );
}

#[test]
fn eval_clamp() {
    let item = case("eval-clamp");
    // @case eval-clamp
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("eval-clamp")
    );
}

#[test]
fn reset_roster_changed() {
    let item = case("reset-roster-changed");
    // @case reset-roster-changed
    assert_eq!(
        reset_after_roster_change(&item.input.state, next_roster_of("reset-roster-changed")),
        expected_state("reset-roster-changed")
    );
}

#[test]
fn reset_roster_same_fingerprint() {
    let item = case("reset-roster-same-fingerprint");
    // @case reset-roster-same-fingerprint
    assert_eq!(
        reset_after_roster_change(
            &item.input.state,
            next_roster_of("reset-roster-same-fingerprint")
        ),
        expected_state("reset-roster-same-fingerprint")
    );
}

#[test]
fn reset_roster_keeps_filesource() {
    let item = case("reset-roster-keeps-filesource");
    // @case reset-roster-keeps-filesource
    assert_eq!(
        reset_after_roster_change(
            &item.input.state,
            next_roster_of("reset-roster-keeps-filesource")
        ),
        expected_state("reset-roster-keeps-filesource")
    );
}

#[test]
fn reset_keyword_clears_format_keeps_mappings() {
    let item = case("reset-keyword-clears-format-keeps-mappings");
    // @case reset-keyword-clears-format-keeps-mappings
    assert_eq!(
        Some(reset_after_keyword_change(
            &item.input.state,
            keywords_of("reset-keyword-clears-format-keeps-mappings")
        )),
        expected_state("reset-keyword-clears-format-keeps-mappings")
    );
}

#[test]
fn reset_format_keeps_files_and_mappings() {
    let item = case("reset-format-keeps-files-and-mappings");
    // @case reset-format-keeps-files-and-mappings
    assert_eq!(
        Some(reset_after_format_change(
            &item.input.state,
            segments_of("reset-format-keeps-files-and-mappings")
        )),
        expected_state("reset-format-keeps-files-and-mappings")
    );
}

#[test]
fn reset_filesource_clears_mappings() {
    let item = case("reset-filesource-clears-mappings");
    // @case reset-filesource-clears-mappings
    assert_eq!(
        Some(reset_after_file_source_change(
            &item.input.state,
            file_source_of("reset-filesource-clears-mappings")
        )),
        expected_state("reset-filesource-clears-mappings")
    );
}

#[test]
fn reset_no_forward() {
    let item = case("reset-no-forward");
    // @case reset-no-forward
    assert_eq!(
        Some(reset_after_keyword_change(
            &item.input.state,
            keywords_of("reset-no-forward")
        )),
        expected_state("reset-no-forward")
    );
}

#[test]
fn rules_all_mapped_custom_name() {
    let item = case("rules-all-mapped-custom-name");
    // @case rules-all-mapped-custom-name
    assert_eq!(
        evaluate(&item.input.state),
        expected_evaluation("rules-all-mapped-custom-name")
    );
}

#[test]
fn reset_roster_from_step1_goes_step2() {
    let item = case("reset-roster-from-step1-goes-step2");
    // @case reset-roster-from-step1-goes-step2
    assert_eq!(
        reset_after_roster_change(
            &item.input.state,
            next_roster_of("reset-roster-from-step1-goes-step2")
        ),
        expected_state("reset-roster-from-step1-goes-step2")
    );
}

/// 单个原语与 spec 一致：只给码、第 6 步恒为 null、最远可达与钳制各自独立。
#[test]
fn primitives_match_spec() {
    // @case eval-step1-no-roster
    assert_eq!(
        advance_block_reason(&case("eval-step1-no-roster").input.state, 1),
        Some(formatname_core::types::BlockReason::NoRoster)
    );
    // @case eval-step6-always-null
    assert_eq!(
        advance_block_reason(&case("eval-step6-always-null").input.state, 6),
        None
    );
    // @case eval-clamp
    assert_eq!(furthest_reachable_step(&case("eval-clamp").input.state), 6);
    // @case eval-clamp
    assert_eq!(clamp_step_to_data(&case("eval-clamp").input.state), 2);
}

/// 夹具里的每个 case 都有对应断言。
#[test]
fn every_fixture_case_is_covered() {
    let mut fixture_ids: Vec<&str> = fixture()
        .cases
        .iter()
        .map(|item| item.id.as_str())
        .collect();
    fixture_ids.sort_unstable();
    let mut covered: Vec<&str> = COVERED_CASE_IDS.to_vec();
    covered.sort_unstable();
    assert_eq!(fixture_ids, covered);
}
