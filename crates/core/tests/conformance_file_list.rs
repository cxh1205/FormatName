//! file-list 一致性测试：读 `spec/conformance/file-list.json`，逐 id 断言。
//!
//! 契约：`spec/file-list.md`。
//! 网页端同构实现：`packages/core-ts/src/fileList.ts`、`naturalSort.ts`、`filename.ts`
//! （测试文件：`packages/core-ts/src/__tests__/conformance.file-list.test.ts`）。
//!
//! 每个 case 只调用**一个**函数，这里按 `input` 形状分派；
//! 断言处用 `// @case <id>` 标注，供 `scripts/check-parity.mjs` 收集 case 覆盖情况。

use std::path::Path;
use std::sync::OnceLock;

use formatname_core::file_list::{
    basename_of, extension_of, format_bytes, parse_file_list, strip_extension,
};
use formatname_core::filename::{
    ColumnIssue, display_char, find_column_issues, has_illegal_chars, illegal_chars_in,
    illegal_chars_label,
};
use formatname_core::natural_sort::{natural_compare, natural_sort_by};
use formatname_core::types::RosterData;
use serde::Deserialize;
use serde_json::{Number, Value};

/// 夹具路径（相对本 crate 的清单目录）。
const FIXTURE_PATH: &str = "../../spec/conformance/file-list.json";

/// 本文件自身的源码：用来检查夹具里的每个 case 都有对应断言。
const SOURCE: &str = include_str!("conformance_file_list.rs");

/// 夹具里的一条 case。
struct Case {
    id: String,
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
                input: case["input"].clone(),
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

// ---------------------------------------------------------------------------
// expected 的结构
// ---------------------------------------------------------------------------

#[derive(Debug, Deserialize)]
struct EntriesExpected {
    entries: Vec<String>,
}

#[derive(Debug, Deserialize)]
struct BasenameExpected {
    basename: String,
}

#[derive(Debug, Deserialize)]
struct ExtensionExpected {
    extension: String,
}

#[derive(Debug, Deserialize)]
struct NameExpected {
    name: String,
}

#[derive(Debug, Deserialize)]
struct TextExpected {
    text: String,
}

#[derive(Debug, Deserialize)]
struct OrderExpected {
    order: Vec<String>,
}

#[derive(Debug, Deserialize)]
struct ItemsOrderExpected {
    order: Vec<Value>,
}

#[derive(Debug, Deserialize)]
struct CompareExpected {
    result: i64,
}

#[derive(Debug, Deserialize)]
struct CharsExpected {
    chars: Vec<String>,
}

#[derive(Debug, Deserialize)]
struct BoolExpected {
    result: bool,
}

#[derive(Debug, Deserialize)]
struct LabelExpected {
    label: String,
}

#[derive(Debug, Deserialize)]
struct IssuesExpected {
    issues: Vec<ColumnIssue>,
}

// ---------------------------------------------------------------------------
// 辅助
// ---------------------------------------------------------------------------

/// JavaScript 的 `String(value)`（排序键用；与网页端一致）。
fn js_string(value: &Value) -> String {
    match value {
        Value::Null => "null".to_string(),
        Value::Bool(flag) => flag.to_string(),
        Value::Number(number) => js_number(number),
        Value::String(text) => text.clone(),
        Value::Array(items) => items
            .iter()
            .map(js_string)
            .collect::<Vec<String>>()
            .join(","),
        Value::Object(_) => "[object Object]".to_string(),
    }
}

/// JavaScript 的数字转字符串。
fn js_number(number: &Number) -> String {
    if let Some(value) = number.as_i64() {
        return value.to_string();
    }
    if let Some(value) = number.as_u64() {
        return value.to_string();
    }
    let value = number.as_f64().unwrap_or(0.0);
    if value.fract() == 0.0 && value.abs() < 1e21 {
        return format!("{}", value as i64);
    }
    value.to_string()
}

/// 排序键：`String(item[field])`。
fn js_sort_key(item: &Value, field: &str) -> String {
    match item.get(field) {
        Some(value) => js_string(value),
        None => "undefined".to_string(),
    }
}

// ---------------------------------------------------------------------------
// 分派：每个 case 只调用一个函数
// ---------------------------------------------------------------------------

fn assert_case(id: &str) {
    let case = load_case(id);
    let input = &case.input;
    let expected = &case.expected;

    // parseFileList
    if let Some(text) = input.get("text").and_then(Value::as_str) {
        let expected: EntriesExpected = decode(expected);
        assert_eq!(parse_file_list(text), expected.entries, "case {id}");
        return;
    }

    // basenameOf
    if let Some(line) = input.get("line").and_then(Value::as_str) {
        let expected: BasenameExpected = decode(expected);
        assert_eq!(basename_of(line), expected.basename, "case {id}");
        return;
    }

    // extensionOf / stripExtension
    if let Some(name) = input.get("name").and_then(Value::as_str) {
        if id.starts_with("filelist-strip-extension") {
            let expected: NameExpected = decode(expected);
            assert_eq!(strip_extension(name), expected.name, "case {id}");
        } else {
            let expected: ExtensionExpected = decode(expected);
            assert_eq!(extension_of(name), expected.extension, "case {id}");
        }
        return;
    }

    // formatBytes
    if input.get("bytes").is_some() {
        let bytes = match input.get("bytes") {
            Some(Value::Number(number)) => number.as_f64(),
            _ => None,
        };
        let expected: TextExpected = decode(expected);
        assert_eq!(format_bytes(bytes), expected.text, "case {id}");
        return;
    }

    // naturalSortBy（键 = 字符串本身）
    if let Some(names) = input.get("names").and_then(Value::as_array) {
        let expected: OrderExpected = decode(expected);
        let names: Vec<String> = names
            .iter()
            .map(|item| item.as_str().unwrap_or_default().to_string())
            .collect();
        let sorted = natural_sort_by(&names, |name: &String| name.to_string());
        assert_eq!(sorted, expected.order, "case {id}");
        return;
    }

    // naturalSortBy（键 = 指定字段）
    if let Some(items) = input.get("items").and_then(Value::as_array) {
        let select_by = input
            .get("selectBy")
            .and_then(Value::as_str)
            .unwrap_or_default()
            .to_string();
        let expected: ItemsOrderExpected = decode(expected);
        let sorted = natural_sort_by(items, |item| js_sort_key(item, &select_by));
        assert_eq!(sorted, expected.order, "case {id}");
        return;
    }

    // naturalCompare
    if let (Some(left), Some(right)) = (
        input.get("left").and_then(Value::as_str),
        input.get("right").and_then(Value::as_str),
    ) {
        let expected: CompareExpected = decode(expected);
        assert_eq!(
            natural_compare(left, right) as i64,
            expected.result,
            "case {id}"
        );
        return;
    }

    // displayChar
    if let Some(value) = input.get("char").and_then(Value::as_str) {
        let expected: TextExpected = decode(expected);
        let actual = match value.chars().next() {
            Some(ch) => display_char(ch),
            None => String::new(),
        };
        assert_eq!(actual, expected.text, "case {id}");
        return;
    }

    // illegalCharsLabel
    if let Some(chars) = input.get("chars").and_then(Value::as_array) {
        let expected: LabelExpected = decode(expected);
        let chars: Vec<char> = chars
            .iter()
            .filter_map(|item| item.as_str().and_then(|text| text.chars().next()))
            .collect();
        assert_eq!(illegal_chars_label(&chars), expected.label, "case {id}");
        return;
    }

    // findColumnIssues
    if input.get("roster").is_some() {
        let expected: IssuesExpected = decode(expected);
        let roster: Option<RosterData> =
            serde_json::from_value(input.get("roster").cloned().unwrap_or(Value::Null)).ok();
        let issues = find_column_issues(roster.as_ref());
        assert_eq!(issues, expected.issues, "case {id}");
        return;
    }

    // illegalCharsIn / hasIllegalChars
    if let Some(value) = input.get("value").and_then(Value::as_str) {
        if id.starts_with("filename-has-illegal-chars") {
            let expected: BoolExpected = decode(expected);
            assert_eq!(has_illegal_chars(value), expected.result, "case {id}");
        } else {
            let expected: CharsExpected = decode(expected);
            let actual: Vec<String> = illegal_chars_in(value)
                .into_iter()
                .map(|ch| ch.to_string())
                .collect();
            assert_eq!(actual, expected.chars, "case {id}");
        }
        return;
    }

    panic!("夹具 {id} 的输入形状无法识别");
}

/// 反序列化 expected。
fn decode<T: for<'de> Deserialize<'de>>(expected: &Value) -> T {
    serde_json::from_value(expected.clone()).expect("反序列化 expected 失败")
}

// ---------------------------------------------------------------------------
// case 断言（每个 case 一个测试，断言处标注 `// @case <id>`）
// ---------------------------------------------------------------------------

#[test]
fn filelist_split_and_trim() {
    // @case filelist-split-and-trim
    assert_case("filelist-split-and-trim");
}

#[test]
fn filelist_blank_lines() {
    // @case filelist-blank-lines
    assert_case("filelist-blank-lines");
}

#[test]
fn filelist_crlf() {
    // @case filelist-crlf
    assert_case("filelist-crlf");
}

#[test]
fn filelist_cr_only() {
    // @case filelist-cr-only
    assert_case("filelist-cr-only");
}

#[test]
fn filelist_path_prefix() {
    // @case filelist-path-prefix
    assert_case("filelist-path-prefix");
}

#[test]
fn filelist_dedupe() {
    // @case filelist-dedupe
    assert_case("filelist-dedupe");
}

#[test]
fn filelist_empty_input() {
    // @case filelist-empty-input
    assert_case("filelist-empty-input");
}

#[test]
fn filelist_basename_posix() {
    // @case filelist-basename-posix
    assert_case("filelist-basename-posix");
}

#[test]
fn filelist_basename_windows() {
    // @case filelist-basename-windows
    assert_case("filelist-basename-windows");
}

#[test]
fn filelist_basename_plain() {
    // @case filelist-basename-plain
    assert_case("filelist-basename-plain");
}

#[test]
fn filelist_basename_blank() {
    // @case filelist-basename-blank
    assert_case("filelist-basename-blank");
}

#[test]
fn filelist_basename_trailing_separator() {
    // @case filelist-basename-trailing-separator
    assert_case("filelist-basename-trailing-separator");
}

#[test]
fn filelist_extension() {
    // @case filelist-extension
    assert_case("filelist-extension");
}

#[test]
fn filelist_extension_no_dot() {
    // @case filelist-extension-no-dot
    assert_case("filelist-extension-no-dot");
}

#[test]
fn filelist_extension_leading_dot() {
    // @case filelist-extension-leading-dot
    assert_case("filelist-extension-leading-dot");
}

#[test]
fn filelist_extension_trailing_dot() {
    // @case filelist-extension-trailing-dot
    assert_case("filelist-extension-trailing-dot");
}

#[test]
fn filelist_extension_multi_dot() {
    // @case filelist-extension-multi-dot
    assert_case("filelist-extension-multi-dot");
}

#[test]
fn filelist_strip_extension() {
    // @case filelist-strip-extension
    assert_case("filelist-strip-extension");
}

#[test]
fn filelist_strip_extension_multi_dot() {
    // @case filelist-strip-extension-multi-dot
    assert_case("filelist-strip-extension-multi-dot");
}

#[test]
fn filelist_strip_extension_no_dot() {
    // @case filelist-strip-extension-no-dot
    assert_case("filelist-strip-extension-no-dot");
}

#[test]
fn filelist_strip_extension_leading_dot() {
    // @case filelist-strip-extension-leading-dot
    assert_case("filelist-strip-extension-leading-dot");
}

#[test]
fn filelist_strip_extension_trailing_dot() {
    // @case filelist-strip-extension-trailing-dot
    assert_case("filelist-strip-extension-trailing-dot");
}

#[test]
fn filelist_format_bytes() {
    // @case filelist-format-bytes
    assert_case("filelist-format-bytes");
}

#[test]
fn filelist_format_bytes_kb() {
    // @case filelist-format-bytes-kb
    assert_case("filelist-format-bytes-kb");
}

#[test]
fn filelist_format_bytes_mb() {
    // @case filelist-format-bytes-mb
    assert_case("filelist-format-bytes-mb");
}

#[test]
fn filelist_format_bytes_unknown() {
    // @case filelist-format-bytes-unknown
    assert_case("filelist-format-bytes-unknown");
}

#[test]
fn naturalsort_basic() {
    // @case naturalsort-basic
    assert_case("naturalsort-basic");
}

#[test]
fn naturalsort_numeric_in_cjk() {
    // @case naturalsort-numeric-in-cjk
    assert_case("naturalsort-numeric-in-cjk");
}

#[test]
fn naturalsort_number_before_text() {
    // @case naturalsort-number-before-text
    assert_case("naturalsort-number-before-text");
}

#[test]
fn naturalsort_leading_zeros() {
    // @case naturalsort-leading-zeros
    assert_case("naturalsort-leading-zeros");
}

#[test]
fn naturalsort_case() {
    // @case naturalsort-case
    assert_case("naturalsort-case");
}

#[test]
fn naturalsort_case_order() {
    // @case naturalsort-case-order
    assert_case("naturalsort-case-order");
}

#[test]
fn naturalsort_cjk() {
    // @case naturalsort-cjk
    assert_case("naturalsort-cjk");
}

#[test]
fn naturalsort_stability() {
    // @case naturalsort-stability
    assert_case("naturalsort-stability");
}

#[test]
fn naturalsort_sort_by_field() {
    // @case naturalsort-sort-by-field
    assert_case("naturalsort-sort-by-field");
}

#[test]
fn naturalsort_chunk_count() {
    // @case naturalsort-chunk-count
    assert_case("naturalsort-chunk-count");
}

#[test]
fn naturalsort_equal() {
    // @case naturalsort-equal
    assert_case("naturalsort-equal");
}

#[test]
fn filename_illegal_chars() {
    // @case filename-illegal-chars
    assert_case("filename-illegal-chars");
}

#[test]
fn filename_illegal_chars_all() {
    // @case filename-illegal-chars-all
    assert_case("filename-illegal-chars-all");
}

#[test]
fn filename_illegal_chars_mixed() {
    // @case filename-illegal-chars-mixed
    assert_case("filename-illegal-chars-mixed");
}

#[test]
fn filename_illegal_chars_none() {
    // @case filename-illegal-chars-none
    assert_case("filename-illegal-chars-none");
}

#[test]
fn filename_control_chars() {
    // @case filename-control-chars
    assert_case("filename-control-chars");
}

#[test]
fn filename_display_char() {
    // @case filename-display-char
    assert_case("filename-display-char");
}

#[test]
fn filename_illegal_chars_label() {
    // @case filename-illegal-chars-label
    assert_case("filename-illegal-chars-label");
}

#[test]
fn filename_has_illegal_chars() {
    // @case filename-has-illegal-chars
    assert_case("filename-has-illegal-chars");
}

#[test]
fn filename_has_illegal_chars_false() {
    // @case filename-has-illegal-chars-false
    assert_case("filename-has-illegal-chars-false");
}

#[test]
fn filename_column_issues() {
    // @case filename-column-issues
    assert_case("filename-column-issues");
}

#[test]
fn filename_column_issues_empty() {
    // @case filename-column-issues-empty
    assert_case("filename-column-issues-empty");
}

#[test]
fn filename_column_issues_no_rows() {
    // @case filename-column-issues-no-rows
    assert_case("filename-column-issues-no-rows");
}

#[test]
fn filename_column_issues_missing_cell() {
    // @case filename-column-issues-missing-cell
    assert_case("filename-column-issues-missing-cell");
}

#[test]
fn filename_column_issues_duplicate_header() {
    // @case filename-column-issues-duplicate-header
    assert_case("filename-column-issues-duplicate-header");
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
    // 夹具里的 case 都跑一遍，避免分派逻辑写错却没被发现。
    for case in &fixture().cases {
        assert_case(&case.id);
    }
}
