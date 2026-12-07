//! 持久化状态的净化、迁移与版本推进（规范见 spec/state-schema.md）。
//!
//! 状态文件可能来自旧版本、被用户手改，或者 localStorage 里是半个 JSON。
//! 这里做一次严格校验：版本 1 先迁移再净化，版本 2 直接净化，未知版本整份丢弃，
//! 字段类型不对就回退到安全默认值。
//!
//! 纯函数：零文件 IO、零时钟读取、零随机数。需要「当前时刻」时由调用方以参数传入。
//!
//! 与 `packages/core-ts/src/persistence.ts` 同构。

use serde_json::{Map, Value};

use crate::text::trim_whitespace;
use crate::types::{
    FileSourceMode, FileSourceState, FormatSegment, MappingPair, RosterData, RosterSource,
    STATE_SCHEMA_VERSION, SegmentKind, StepIndex, WorkflowState,
};

/// 迁移的源版本：v1 → v2（spec/state-schema.md §4.2）。
const LEGACY_SCHEMA_VERSION: u32 = 1;

/// 净化持久化状态（spec/state-schema.md §5）。
///
/// 版本分派：`2` 直接净化；`1` 先迁移再净化；
/// 其它（`0` / `3` / `99` / 缺失 / 字符串 `"2"` / 非对象）返回 `None`。
/// 净化不改动合法字段的值，也不修改入参。
pub fn sanitize_state(input: &Value) -> Option<WorkflowState> {
    let raw = as_plain_object(input)?;

    match version_number(raw.get("version")) {
        Some(version) if version == STATE_SCHEMA_VERSION as f64 => Some(sanitize_v2(raw)),
        Some(version) if version == LEGACY_SCHEMA_VERSION as f64 => {
            let migrated = migrate_state(input)?;
            let migrated_raw = migrated.as_object().expect("迁移结果一定是普通对象");
            Some(sanitize_v2(migrated_raw))
        }
        _ => None,
    }
}

/// v1 → v2 迁移（纯函数，spec/state-schema.md §4.3）。
///
/// 复制入参的全部自有键（含未知键），不删除、不改写任何业务字段；
/// `version` 置为 `2`；`revision` / `updatedAt` 缺失时补默认值，已存在则原样保留
/// （值是否合法由净化层判定）。
///
/// 版本不是数字 `1` 一律返回 `None`。
pub fn migrate_state(input: &Value) -> Option<Value> {
    let raw = as_plain_object(input)?;

    match version_number(raw.get("version")) {
        Some(version) if version == LEGACY_SCHEMA_VERSION as f64 => {}
        _ => return None,
    }

    let mut migrated = raw.clone();
    migrated.insert("version".to_string(), Value::from(STATE_SCHEMA_VERSION));
    if !migrated.contains_key("revision") {
        migrated.insert("revision".to_string(), Value::from(0u64));
    }
    if !migrated.contains_key("updatedAt") {
        migrated.insert("updatedAt".to_string(), Value::from(""));
    }
    Some(Value::Object(migrated))
}

/// 写盘前的版本推进（纯函数，spec/state-schema.md §6.2）：`revision + 1` 并写入 `updated_at`。
///
/// 时刻由调用方以参数传入，核心不读时钟。
pub fn bump_revision(state: &WorkflowState, updated_at: &str) -> WorkflowState {
    let mut next = state.clone();
    next.revision = next.revision.saturating_add(1);
    next.updated_at = updated_at.to_string();
    next
}

/// 普通对象：不是 `null`、不是数组。
fn as_plain_object(value: &Value) -> Option<&Map<String, Value>> {
    value.as_object()
}

/// 取版本号（必须是数字；字符串 `"2"` 不算）。
fn version_number(value: Option<&Value>) -> Option<f64> {
    value?.as_f64()
}

/// 按 v2 结构逐字段净化。输出的键集合固定为 spec/state-schema.md §3.1 的 10 个字段。
fn sanitize_v2(raw: &Map<String, Value>) -> WorkflowState {
    WorkflowState {
        step: sanitize_step(raw.get("step")),
        roster_fingerprint: string_field(raw.get("rosterFingerprint")),
        roster: sanitize_roster(raw.get("roster")),
        selected_keywords: sanitize_keywords(raw.get("selectedKeywords")),
        format_segments: sanitize_segments(raw.get("formatSegments")),
        file_source: sanitize_file_source(raw.get("fileSource")),
        mappings: sanitize_mappings(raw.get("mappings")),
        version: STATE_SCHEMA_VERSION,
        revision: sanitize_revision(raw.get("revision")),
        updated_at: sanitize_updated_at(raw.get("updatedAt")),
    }
}

/// `step` 必须是 1..6 的整数，越界或非整数回退为 `1`。
fn sanitize_step(value: Option<&Value>) -> StepIndex {
    match value.and_then(Value::as_f64) {
        Some(step) if (1.0..=6.0).contains(&step) && step.fract() == 0.0 => step as StepIndex,
        _ => 1,
    }
}

/// 取字符串字段；不是字符串则回退空串。
fn string_field(value: Option<&Value>) -> String {
    value
        .and_then(Value::as_str)
        .map(str::to_string)
        .unwrap_or_default()
}

/// 花名册净化：`headers` 必须是字符串数组、`rows` 必须是数组，否则整份丢弃为 `None`。
///
/// 行宽按表头宽度补齐（缺列补空串）或截断（多列丢弃）；不是字符串数组的行整行丢弃。
fn sanitize_roster(value: Option<&Value>) -> Option<RosterData> {
    let raw = value?.as_object()?;

    let headers = string_array(raw.get("headers"))?;
    let raw_rows = raw.get("rows")?.as_array()?;

    let width = headers.len();
    let mut rows: Vec<Vec<String>> = Vec::new();
    for raw_row in raw_rows {
        // 该行不是字符串数组 → 整行丢弃（不做逐格转换）。
        let Some(cells) = string_array(Some(raw_row)) else {
            continue;
        };
        let mut row = cells;
        if row.len() < width {
            row.resize(width, String::new());
        } else if row.len() > width {
            row.truncate(width);
        }
        rows.push(row);
    }

    let source = match raw.get("source").and_then(Value::as_str) {
        Some("xlsx") => RosterSource::Xlsx,
        Some("csv") => RosterSource::Csv,
        Some("clipboard-html") => RosterSource::ClipboardHtml,
        _ => RosterSource::ClipboardText,
    };

    Some(RosterData {
        headers,
        rows,
        source,
    })
}

/// 取字符串数组；不是字符串数组返回 `None`（空数组是合法的字符串数组）。
fn string_array(value: Option<&Value>) -> Option<Vec<String>> {
    let items = value?.as_array()?;
    if !items.iter().all(Value::is_string) {
        return None;
    }
    Some(
        items
            .iter()
            .map(|item| item.as_str().unwrap_or_default().to_string())
            .collect(),
    )
}

/// 关键词净化：必须是字符串数组（全有或全无）；丢弃 `trim()` 为空串的项，其余原样保留。
fn sanitize_keywords(value: Option<&Value>) -> Vec<String> {
    let Some(items) = string_array(value) else {
        return Vec::new();
    };
    items
        .into_iter()
        .filter(|keyword| !trim_whitespace(keyword).is_empty())
        .collect()
}

/// 格式编排净化：逐项校验，非法项整段丢弃。
///
/// `id` 缺失或空白时按「kind-原始下标」确定性补齐（禁止随机数，否则同输入两次结果不同）。
fn sanitize_segments(value: Option<&Value>) -> Vec<FormatSegment> {
    let Some(items) = value.and_then(Value::as_array) else {
        return Vec::new();
    };

    let mut segments: Vec<FormatSegment> = Vec::new();
    for (index, item) in items.iter().enumerate() {
        let Some(raw) = item.as_object() else {
            continue;
        };
        let kind = match raw.get("kind").and_then(Value::as_str) {
            Some("field") => SegmentKind::Field,
            Some("separator") => SegmentKind::Separator,
            _ => continue,
        };
        let Some(segment_value) = raw.get("value").and_then(Value::as_str) else {
            continue;
        };
        let id = match raw.get("id").and_then(Value::as_str) {
            Some(id) if !trim_whitespace(id).is_empty() => id.to_string(),
            _ => format!("{}-{}", kind_name(kind), index),
        };
        segments.push(FormatSegment {
            id,
            kind,
            value: segment_value.to_string(),
        });
    }
    segments
}

/// 段类型的小写名字（与序列化形态一致）。
fn kind_name(kind: SegmentKind) -> &'static str {
    match kind {
        SegmentKind::Field => "field",
        SegmentKind::Separator => "separator",
    }
}

/// 文件来源净化：`mode` 非法回退 `pasted-list`；可选键不合法时直接不写该键。
fn sanitize_file_source(value: Option<&Value>) -> FileSourceState {
    let Some(raw) = value.and_then(Value::as_object) else {
        return FileSourceState {
            mode: FileSourceMode::PastedList,
            pasted_text: None,
            folder_path: None,
            entries: Vec::new(),
        };
    };

    let mode = match raw.get("mode").and_then(Value::as_str) {
        Some("folder") => FileSourceMode::Folder,
        _ => FileSourceMode::PastedList,
    };
    let pasted_text = raw
        .get("pastedText")
        .and_then(Value::as_str)
        .map(str::to_string);
    let folder_path = raw
        .get("folderPath")
        .and_then(Value::as_str)
        .filter(|path| !trim_whitespace(path).is_empty())
        .map(str::to_string);
    let entries = sanitize_entries(raw.get("entries"));

    FileSourceState {
        mode,
        pasted_text,
        folder_path,
        entries,
    }
}

/// `entries` 必须是字符串数组；丢弃 `trim()` 为空串的项，保留项原样保留。
fn sanitize_entries(value: Option<&Value>) -> Vec<String> {
    let Some(items) = string_array(value) else {
        return Vec::new();
    };
    items
        .into_iter()
        .filter(|entry| !trim_whitespace(entry).is_empty())
        .collect()
}

/// 映射净化：`file_name` 必须非空、`row_index` 必须是有限数（合法时向零截断）。
fn sanitize_mappings(value: Option<&Value>) -> Vec<MappingPair> {
    let Some(items) = value.and_then(Value::as_array) else {
        return Vec::new();
    };

    let mut mappings: Vec<MappingPair> = Vec::new();
    for item in items {
        let Some(raw) = item.as_object() else {
            continue;
        };
        let Some(file_name) = raw.get("fileName").and_then(Value::as_str) else {
            continue;
        };
        if trim_whitespace(file_name).is_empty() {
            continue;
        }
        let Some(row_index) = raw.get("rowIndex").and_then(Value::as_f64) else {
            continue;
        };
        if !row_index.is_finite() {
            continue;
        }
        let custom_name = raw
            .get("customName")
            .and_then(Value::as_str)
            .filter(|name| !trim_whitespace(name).is_empty())
            .map(str::to_string);

        mappings.push(MappingPair {
            file_name: file_name.to_string(),
            row_index: row_index.trunc() as i64,
            custom_name,
        });
    }
    mappings
}

/// `revision` 净化：恒为 ≥ 0 的整数（负数归零、小数向零截断）。
fn sanitize_revision(value: Option<&Value>) -> u64 {
    let Some(number) = value.and_then(Value::as_f64) else {
        return 0;
    };
    if !number.is_finite() {
        return 0;
    }
    let truncated = number.trunc();
    if truncated <= 0.0 {
        return 0;
    }
    if truncated >= u64::MAX as f64 {
        return u64::MAX;
    }
    truncated as u64
}

/// `updated_at` 净化：必须是 ISO 8601 形状的字符串，否则回退空串（未知时间）。
fn sanitize_updated_at(value: Option<&Value>) -> String {
    match value.and_then(Value::as_str) {
        Some(text) if is_iso8601_shape(text) => text.to_string(),
        _ => String::new(),
    }
}

/// ISO 8601 形状校验（只看形状，不校验日历有效性）。
///
/// 合法形状：`YYYY-MM-DDTHH:mm:ss`，可选 1–9 位小数秒，可选 `Z` 或 `±HH:MM` 时区；
/// 时区可省略。空串是「未知时间」的合法取值。
///
/// 等价于正则 `^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d{1,9})?(Z|[+-]\d{2}:\d{2})?$`
/// （ASCII 数字、`Z` 大写）。
pub fn is_iso8601_shape(value: &str) -> bool {
    let chars: Vec<char> = value.chars().collect();
    if chars.len() < 19 {
        return false;
    }

    // YYYY-MM-DDTHH:mm:ss
    if !all_ascii_digits(&chars[0..4]) || chars[4] != '-' {
        return false;
    }
    if !all_ascii_digits(&chars[5..7]) || chars[7] != '-' {
        return false;
    }
    if !all_ascii_digits(&chars[8..10]) || chars[10] != 'T' {
        return false;
    }
    if !all_ascii_digits(&chars[11..13]) || chars[13] != ':' {
        return false;
    }
    if !all_ascii_digits(&chars[14..16]) || chars[16] != ':' {
        return false;
    }
    if !all_ascii_digits(&chars[17..19]) {
        return false;
    }

    let mut index = 19usize;

    // 可选小数秒（1–9 位）
    if index < chars.len() && chars[index] == '.' {
        index += 1;
        let start = index;
        while index < chars.len() && chars[index].is_ascii_digit() {
            index += 1;
        }
        let digits = index - start;
        if digits == 0 || digits > 9 {
            return false;
        }
    }

    // 可选时区：`Z` 或 `±HH:MM`
    if index < chars.len() {
        match chars[index] {
            'Z' => index += 1,
            '+' | '-' => {
                index += 1;
                if index + 5 > chars.len() {
                    return false;
                }
                if !all_ascii_digits(&chars[index..index + 2]) || chars[index + 2] != ':' {
                    return false;
                }
                if !all_ascii_digits(&chars[index + 3..index + 5]) {
                    return false;
                }
                index += 5;
            }
            _ => return false,
        }
    }

    index == chars.len()
}

/// 全部是 ASCII 数字（正则里的 `\d` 只认 ASCII 数字）。
fn all_ascii_digits(chars: &[char]) -> bool {
    chars.iter().all(|ch| ch.is_ascii_digit())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn json(raw: &str) -> Value {
        serde_json::from_str(raw).expect("测试用 JSON 不合法")
    }

    #[test]
    fn 未知版本整份丢弃() {
        assert!(sanitize_state(&json("{\"version\":99}")).is_none());
        assert!(sanitize_state(&json("{\"version\":0}")).is_none());
        assert!(sanitize_state(&json("{\"version\":3}")).is_none());
        assert!(sanitize_state(&json("{\"version\":\"2\"}")).is_none());
        assert!(sanitize_state(&json("{}")).is_none());
        assert!(sanitize_state(&json("null")).is_none());
        assert!(sanitize_state(&json("[]")).is_none());
        assert!(sanitize_state(&json("42")).is_none());
    }

    #[test]
    fn 段_id_兜底是确定性的() {
        let input =
            json("{\"version\":2,\"formatSegments\":[{\"kind\":\"field\",\"value\":\"a\"}]}");
        let first = sanitize_state(&input).expect("净化失败");
        let second = sanitize_state(&input).expect("净化失败");
        assert_eq!(first, second);
        assert_eq!(first.format_segments[0].id, "field-0");
    }

    #[test]
    fn 迁移保留未知键() {
        let migrated =
            migrate_state(&json("{\"version\":1,\"unknownKey\":\"x\"}")).expect("迁移失败");
        assert_eq!(migrated["unknownKey"], Value::from("x"));
        assert_eq!(migrated["version"], Value::from(2u32));
        assert_eq!(migrated["revision"], Value::from(0u64));
        assert_eq!(migrated["updatedAt"], Value::from(""));
    }

    #[test]
    fn revision_归零与截断() {
        let state = sanitize_state(&json("{\"version\":2,\"revision\":-3}")).expect("净化失败");
        assert_eq!(state.revision, 0);
        let state = sanitize_state(&json("{\"version\":2,\"revision\":7.9}")).expect("净化失败");
        assert_eq!(state.revision, 7);
    }

    #[test]
    fn updated_at_形状校验() {
        assert!(is_iso8601_shape("2026-02-03T04:05:06.000Z"));
        assert!(is_iso8601_shape("2026-02-03T04:05:06"));
        assert!(is_iso8601_shape("2026-02-03T04:05:06+08:00"));
        assert!(is_iso8601_shape("2026-13-45T99:99:99"));
        assert!(!is_iso8601_shape("2026/02/03 04:05:06"));
        assert!(!is_iso8601_shape("2026-02-03T04:05:06.1234567890Z"));
        assert!(!is_iso8601_shape("2026-02-03T04:05:06z"));
    }

    #[test]
    fn 推进版本号() {
        let state = sanitize_state(&json("{\"version\":2,\"revision\":7}")).expect("净化失败");
        let next = bump_revision(&state, "2026-02-04T00:00:00.000Z");
        assert_eq!(next.revision, 8);
        assert_eq!(next.updated_at, "2026-02-04T00:00:00.000Z");
        assert_eq!(state.revision, 7);
    }
}
