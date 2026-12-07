//! fingerprint 的一致性测试：读 `spec/conformance/fingerprint.json`，逐 id 断言。
//!
//! 与网页端 `packages/core-ts/src/__tests__/conformance.fingerprint.test.ts`
//! 读同一份夹具，指纹必须逐字节相等。

use formatname_core::fingerprint::roster_fingerprint;
use formatname_core::types::{RosterData, RosterSource};
use serde::Deserialize;

const FIXTURE_JSON: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/fingerprint.json"
));

#[derive(Debug, Deserialize)]
struct FingerprintCase {
    id: String,
    #[allow(dead_code)]
    note: String,
    input: FingerprintInput,
    expected: FingerprintExpected,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct FingerprintInput {
    roster: RosterData,
}

#[derive(Debug, Deserialize)]
struct FingerprintExpected {
    fingerprint: String,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct Fixture {
    area: String,
    cases: Vec<FingerprintCase>,
}

fn fixture() -> Fixture {
    serde_json::from_str(FIXTURE_JSON).expect("指纹夹具应当是合法 JSON")
}

/// 把夹具里的来源标记转成枚举（夹具用字符串，枚举用 serde 的重命名）。
fn roster_of(input: &RosterData) -> RosterData {
    RosterData {
        headers: input.headers.clone(),
        rows: input.rows.clone(),
        source: match input.source {
            RosterSource::Xlsx => RosterSource::Xlsx,
            RosterSource::Csv => RosterSource::Csv,
            RosterSource::ClipboardHtml => RosterSource::ClipboardHtml,
            RosterSource::ClipboardText => RosterSource::ClipboardText,
        },
    }
}

#[test]
fn fingerprint_area_is_named() {
    assert_eq!(fixture().area, "fingerprint");
}

#[test]
fn fingerprint_cases_are_all_asserted() {
    assert_eq!(fixture().cases.len(), 7);
}

#[test]
// @case fp-basic
fn fp_basic() {
    let case = find("fp-basic");
    let roster = roster_of(&case.input.roster);
    assert_eq!(roster_fingerprint(&roster), case.expected.fingerprint);
}

#[test]
// @case fp-source-independent
fn fp_source_independent() {
    let case = find("fp-source-independent");
    let roster = roster_of(&case.input.roster);
    assert_eq!(roster_fingerprint(&roster), case.expected.fingerprint);
}

#[test]
// @case fp-differs-on-cell
fn fp_differs_on_cell() {
    let case = find("fp-differs-on-cell");
    let roster = roster_of(&case.input.roster);
    assert_eq!(roster_fingerprint(&roster), case.expected.fingerprint);
}

#[test]
// @case fp-utf8
fn fp_utf8() {
    let case = find("fp-utf8");
    let roster = roster_of(&case.input.roster);
    assert_eq!(roster_fingerprint(&roster), case.expected.fingerprint);
}

#[test]
// @case fp-rows-count
fn fp_rows_count() {
    let case = find("fp-rows-count");
    let roster = roster_of(&case.input.roster);
    assert_eq!(roster_fingerprint(&roster), case.expected.fingerprint);
}

#[test]
// @case fp-separator-collision
fn fp_separator_collision() {
    let case = find("fp-separator-collision");
    let roster = roster_of(&case.input.roster);
    assert_eq!(roster_fingerprint(&roster), case.expected.fingerprint);
}

#[test]
// @case fp-separator-collision-alt
fn fp_separator_collision_alt() {
    let case = find("fp-separator-collision-alt");
    let roster = roster_of(&case.input.roster);
    assert_eq!(roster_fingerprint(&roster), case.expected.fingerprint);
}

fn find(id: &str) -> FingerprintCase {
    fixture()
        .cases
        .into_iter()
        .find(|case| case.id == id)
        .unwrap_or_else(|| panic!("夹具里找不到 case：{id}"))
}
