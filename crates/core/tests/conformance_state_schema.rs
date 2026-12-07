//! 状态结构 / 净化 / 迁移一致性测试。
//!
//! 夹具：`spec/conformance/state-schema.json`（16 个 case）。契约：`spec/state-schema.md`。
//!
//! 逐 case 全量比对净化结果（非法输入的 `expected` 为 `null`），
//! 断言处用 `// @case <id>` 标注，供 `scripts/check-parity.mjs` 收集 case 覆盖情况。
//!
//! 网页端同构实现：`packages/core-ts/src/persistence.ts`
//! （测试文件：`packages/core-ts/src/__tests__/conformance.state-schema.test.ts`）。

use std::path::Path;
use std::sync::OnceLock;

use formatname_core::state::sanitize_state;
use formatname_core::types::WorkflowState;
use serde_json::Value;

/// 夹具路径（相对本 crate 的清单目录）。
const FIXTURE_PATH: &str = "../../spec/conformance/state-schema.json";

/// 本文件自身的源码：用来检查夹具里的每个 case 都有对应断言。
const SOURCE: &str = include_str!("conformance_state_schema.rs");

/// 夹具里的一条 case。
struct Case {
    id: String,
    /// `input.state`：故意给非法输入（可能是任意值，也可能是缺字段的状态）。
    input: Value,
    expected: Value,
}

/// 读进来的夹具。
struct Fixture {
    cases: Vec<Case>,
}

/// 夹具只读一次。
fn fixture() -> &'static Fixture {
    static FIXTURE: OnceLock<Fixture> = OnceLock::new();
    FIXTURE.get_or_init(|| {
        let path = Path::new(env!("CARGO_MANIFEST_DIR")).join(FIXTURE_PATH);
        let text = std::fs::read_to_string(&path)
            .unwrap_or_else(|error| panic!("读取一致性夹具失败：{}（{error}）", path.display()));
        let data: Value = serde_json::from_str(&text).expect("解析一致性夹具失败");
        let raw_cases = data["cases"]
            .as_array()
            .expect("夹具缺少 cases 数组")
            .clone();
        let cases = raw_cases
            .iter()
            .map(|case| Case {
                id: case["id"].as_str().expect("case 缺少 id").to_string(),
                input: case["input"]["state"].clone(),
                expected: case["expected"].clone(),
            })
            .collect();
        Fixture { cases }
    })
}

/// 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。
fn load_case(id: &str) -> &'static Case {
    fixture()
        .cases
        .iter()
        .find(|case| case.id == id)
        .unwrap_or_else(|| panic!("夹具里没有 case：{id}"))
}

/// 跑一个 case：净化输入，再与 expected 反序列化后的结果比对。
fn assert_case(id: &str) {
    let case = load_case(id);
    let actual = sanitize_state(&case.input);
    let expected: Option<WorkflowState> =
        serde_json::from_value(case.expected.clone()).expect("反序列化 expected 失败");
    assert_eq!(actual, expected, "case {id}");
}

#[test]
fn sanitize_ok() {
    // @case sanitize-ok
    assert_case("sanitize-ok");
}

#[test]
fn sanitize_version_mismatch() {
    // @case sanitize-version-mismatch
    assert_case("sanitize-version-mismatch");
}

#[test]
fn sanitize_not_object() {
    // @case sanitize-not-object
    assert_case("sanitize-not-object");
}

#[test]
fn sanitize_bad_step() {
    // @case sanitize-bad-step
    assert_case("sanitize-bad-step");
}

#[test]
fn sanitize_roster_row_width() {
    // @case sanitize-roster-row-width
    assert_case("sanitize-roster-row-width");
}

#[test]
fn sanitize_roster_source_unknown() {
    // @case sanitize-roster-source-unknown
    assert_case("sanitize-roster-source-unknown");
}

#[test]
fn sanitize_segments() {
    // @case sanitize-segments
    assert_case("sanitize-segments");
}

#[test]
fn sanitize_filesource() {
    // @case sanitize-filesource
    assert_case("sanitize-filesource");
}

#[test]
fn sanitize_mappings() {
    // @case sanitize-mappings
    assert_case("sanitize-mappings");
}

#[test]
fn migrate_v1_to_v2() {
    // @case migrate-v1-to-v2
    assert_case("migrate-v1-to-v2");
}

#[test]
fn revision_increment() {
    // @case revision-increment
    assert_case("revision-increment");
}

#[test]
fn conflict_detected() {
    // @case conflict-detected
    assert_case("conflict-detected");
}

#[test]
fn sanitize_version_missing_null() {
    // @case sanitize-version-missing-null
    assert_case("sanitize-version-missing-null");
}

#[test]
fn sanitize_revision_invalid() {
    // @case sanitize-revision-invalid
    assert_case("sanitize-revision-invalid");
}

#[test]
fn sanitize_updated_at_invalid() {
    // @case sanitize-updated-at-invalid
    assert_case("sanitize-updated-at-invalid");
}

#[test]
fn sanitize_roster_invalid() {
    // @case sanitize-roster-invalid
    assert_case("sanitize-roster-invalid");
}

#[test]
fn 夹具里的每个_case_都有对应断言() {
    for case in &fixture().cases {
        assert!(
            SOURCE.contains(&format!("// @case {}\n", case.id)),
            "缺少 case 断言：{}",
            case.id
        );
    }
}
