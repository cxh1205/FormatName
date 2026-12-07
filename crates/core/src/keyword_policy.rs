//! 关键词推荐（契约见 `spec/keyword-policy.md` §2）。
//!
//! 与 `packages/core-ts/src/keywordPolicy.ts` 同构：纯函数、零文件 IO、零平台 API、零文案。
//!
//! 硬约束（AGENTS.md §1.8 / §8）：
//! - 核心只产出**码**（`reasonCode` / `reason_code`），不产出任何文案；
//! - 关键词推荐**不可插拔**：没有策略注册表，唯一入口是 [`recommend_keywords`]；
//! - 阈值与开关统一走 `KeywordPolicy`：调用方给出的字段逐字段覆盖默认值，未给出的字段取默认值。
//!
//! 判定顺序（spec §2.2，逐列短路求值，命中即止）：
//! `EMPTY` → `SERIAL` → `SHORT_NUMERIC` → `DATE` → 归类（`name` / `id` / `unique` / `duplicates`）。
//!
//! 要点：
//! - `unique == 0` 的列整列丢弃：既不推荐，也不进 `skipped`；
//! - `SHORT_NUMERIC` / `DATE` 早于号码类 / 姓名类归类；
//! - `LONG_TEXT` 只作用于「其余」列，且被它跳过的列**仍留在 `usable` 里**（spec §2.3 / §6 C8）。

use std::cmp::Ordering;
use std::sync::LazyLock;

use regex::{Regex, RegexBuilder};
use serde::{Deserialize, Deserializer, Serialize};

use crate::types::{
    KeywordPolicy, KeywordReasonCode, KeywordRecommendation, KeywordSkipReasonCode, Numbering,
    RosterColumnStats, SkippedColumn,
};

/* ------------------------------------------------------------------ *
 * 表头正则（spec §2.7，逐字复制）
 *
 * - 大小写不敏感（TS 用 `/i`，Rust 用 `RegexBuilder::case_insensitive(true)`）；
 * - 空白一律写成 `[ \t]*`（不用 `\s`，避免两端 Unicode 空白差异）；
 * - 不使用反向引用与前后瞻（Rust `regex` 不支持）；
 * - 对表头做**非锚定搜索**：表头任意位置出现匹配即算命中。
 * ------------------------------------------------------------------ */

/// 姓名类列：中英文都要覆盖。
const NAME_SOURCE: &str = r"姓名|名字|学生姓名|学员姓名|曾用名|别名|花名|昵称|英文名|student[ \t]*name|(^|[^a-z])name([^a-z]|$)";

/// 号码 / 联系方式类列：学号、工号、考号、证件、手机号、邮箱等。
const ID_SOURCE: &str = r"学号|工号|学籍号|考号|考生号|准考证|编号|身份证|证件|护照|通行证|社保|手机|电话|联系方式|邮箱|email|student[ \t]*id|employee[ \t]*id|(^|[^a-z])id([^a-z]|$)";

/// 序号类列：名字就说明它只是行号，不适合参与匹配。
const SERIAL_SOURCE: &str =
    r"序号|流水号|行号|顺序|排序|(^|[^a-z])index([^a-z]|$)|(^|[^a-z])no\.?([^a-z]|$)";

/// 日期 / 时间类列。
const DATE_SOURCE: &str = r"日期|时间|生日|出生|入学|毕业|date|time";

/// 编译一条表头正则：大小写不敏感。
fn build_pattern(source: &str) -> Regex {
    RegexBuilder::new(source)
        .case_insensitive(true)
        .build()
        .expect("header pattern must be a valid regular expression")
}

static NAME_PATTERN: LazyLock<Regex> = LazyLock::new(|| build_pattern(NAME_SOURCE));
static ID_PATTERN: LazyLock<Regex> = LazyLock::new(|| build_pattern(ID_SOURCE));
static SERIAL_PATTERN: LazyLock<Regex> = LazyLock::new(|| build_pattern(SERIAL_SOURCE));
static DATE_PATTERN: LazyLock<Regex> = LazyLock::new(|| build_pattern(DATE_SOURCE));

/// 表头是否命中姓名类正则。
pub fn is_name_header(header: &str) -> bool {
    NAME_PATTERN.is_match(header)
}

/// 表头是否命中号码 / 联系方式类正则。
pub fn is_id_header(header: &str) -> bool {
    ID_PATTERN.is_match(header)
}

/// 表头是否命中序号类正则。
pub fn is_serial_header(header: &str) -> bool {
    SERIAL_PATTERN.is_match(header)
}

/// 表头是否命中日期 / 时间类正则。
pub fn is_date_header(header: &str) -> bool {
    DATE_PATTERN.is_match(header)
}

/* ------------------------------------------------------------------ *
 * 策略解析（spec §2.1）
 * ------------------------------------------------------------------ */

/// 调用方传入的策略：**可缺字段**。
///
/// 与 TS 的 `Partial<KeywordPolicy>` 对应：缺字段、`null` 或类型不对都回落到默认值；
/// 字段的最终生效值由 [`resolve_policy`] 给出。
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", default)]
pub struct KeywordPolicyInput {
    /// 纯数字且位数不超过该值的列按 `SHORT_NUMERIC` 跳过。
    #[serde(deserialize_with = "de_optional_number")]
    pub short_numeric_digits: Option<f64>,
    /// 无重复且最长取值超过该值的列按 `LONG_TEXT` 跳过。
    #[serde(deserialize_with = "de_optional_number")]
    pub long_text_limit: Option<f64>,
    /// 推荐列数上限；`null` / 缺失表示不限制。
    #[serde(deserialize_with = "de_optional_number")]
    pub max_columns: Option<f64>,
    /// 是否把有重复值的列追加进推荐。
    #[serde(deserialize_with = "de_optional_bool")]
    pub include_duplicate_columns: Option<bool>,
    /// 推荐列的编号方式。
    #[serde(deserialize_with = "de_optional_numbering")]
    pub numbering: Option<Numbering>,
}

/// 读取一个可选数字：不是数字（含 `null`）时按「未给出」处理。
fn de_optional_number<'de, D>(deserializer: D) -> Result<Option<f64>, D::Error>
where
    D: Deserializer<'de>,
{
    let value = serde_json::Value::deserialize(deserializer)?;
    Ok(match value {
        serde_json::Value::Number(number) => number.as_f64(),
        _ => None,
    })
}

/// 读取一个可选布尔：不是布尔（含 `null`）时按「未给出」处理。
fn de_optional_bool<'de, D>(deserializer: D) -> Result<Option<bool>, D::Error>
where
    D: Deserializer<'de>,
{
    let value = serde_json::Value::deserialize(deserializer)?;
    Ok(match value {
        serde_json::Value::Bool(flag) => Some(flag),
        _ => None,
    })
}

/// 读取编号方式：只认 `priority` / `quality`，其它值按「未给出」处理。
fn de_optional_numbering<'de, D>(deserializer: D) -> Result<Option<Numbering>, D::Error>
where
    D: Deserializer<'de>,
{
    let value = serde_json::Value::deserialize(deserializer)?;
    Ok(match value {
        serde_json::Value::String(text) => match text.as_str() {
            "priority" => Some(Numbering::Priority),
            "quality" => Some(Numbering::Quality),
            _ => None,
        },
        _ => None,
    })
}

/// 非负整数阈值：`None`（缺失 / `null` / 非法类型 / 非有限数）→ 默认值；
/// 非整数取 `floor`；负数视作 0。
fn resolve_threshold(value: Option<f64>, fallback: i64) -> i64 {
    match value {
        None => fallback,
        Some(raw) if !raw.is_finite() => fallback,
        Some(raw) => {
            let floored = raw.floor();
            if floored < 0.0 { 0 } else { floored as i64 }
        }
    }
}

/// 推荐列数上限：`None`（缺失 / `null` / 非法类型 / 非有限数）→ 不限制；
/// 非整数取 `floor`；`< 1` → 不限制。
fn resolve_max_columns(value: Option<f64>) -> Option<i64> {
    match value {
        None => None,
        Some(raw) if !raw.is_finite() => None,
        Some(raw) => {
            let floored = raw.floor();
            if floored < 1.0 {
                None
            } else {
                Some(floored as i64)
            }
        }
    }
}

/// 最终生效的策略：逐字段覆盖默认值，非法值按 spec §2.1 的表回落。
///
/// 默认值只在 `KeywordPolicy::default()`（`types.rs`）里定义一处。
pub fn resolve_policy(input: Option<&KeywordPolicyInput>) -> KeywordPolicy {
    let defaults = KeywordPolicy::default();
    match input {
        None => defaults,
        Some(source) => KeywordPolicy {
            short_numeric_digits: resolve_threshold(
                source.short_numeric_digits,
                defaults.short_numeric_digits,
            ),
            long_text_limit: resolve_threshold(source.long_text_limit, defaults.long_text_limit),
            max_columns: resolve_max_columns(source.max_columns),
            include_duplicate_columns: source
                .include_duplicate_columns
                .unwrap_or(defaults.include_duplicate_columns),
            numbering: source.numbering.unwrap_or(defaults.numbering),
        },
    }
}

impl From<&KeywordPolicy> for KeywordPolicyInput {
    /// 把一份完整策略转成「全字段给出」的输入。
    fn from(policy: &KeywordPolicy) -> Self {
        Self {
            short_numeric_digits: Some(policy.short_numeric_digits as f64),
            long_text_limit: Some(policy.long_text_limit as f64),
            max_columns: policy.max_columns.map(|value| value as f64),
            include_duplicate_columns: Some(policy.include_duplicate_columns),
            numbering: Some(policy.numbering),
        }
    }
}

impl From<&KeywordPolicyInput> for KeywordPolicy {
    /// 把输入按 spec §2.1 解析成最终生效值。
    fn from(input: &KeywordPolicyInput) -> Self {
        resolve_policy(Some(input))
    }
}

/* ------------------------------------------------------------------ *
 * 列归类
 * ------------------------------------------------------------------ */

/// 列质量排序（spec §2.4，全文唯一定义）：
/// 1. 非空率降序；2. 唯一值数降序；3. 列序升序。
///
/// `index` 互不相同，因此这是全序，不存在并列歧义。
fn by_quality(left: &RosterColumnStats, right: &RosterColumnStats) -> Ordering {
    right
        .non_empty_rate
        .total_cmp(&left.non_empty_rate)
        .then_with(|| right.unique.cmp(&left.unique))
        .then_with(|| left.index.cmp(&right.index))
}

/// 归类结果（spec §2.3）。
#[derive(Debug, Clone, PartialEq)]
pub struct RankedColumns {
    /// 通过 `EMPTY` / `SERIAL` / `SHORT_NUMERIC` / `DATE` 判定的列。
    ///
    /// **包含**被 `LONG_TEXT` 跳过的列（spec §2.3 / §6 C8），兜底时按它取第一列。
    pub usable: Vec<RosterColumnStats>,
    /// 姓名类（优先级 2）。
    pub name: Vec<RosterColumnStats>,
    /// 号码类（优先级 1），未命中姓名正则才算。
    pub id: Vec<RosterColumnStats>,
    /// 其余无重复且不超长的列（优先级 3）。
    pub unique: Vec<RosterColumnStats>,
    /// 其余有重复值的列：默认不推荐，`includeDuplicateColumns = true` 时追加到末尾。
    pub duplicates: Vec<RosterColumnStats>,
    /// 被跳过的列与原因码（每列最多一条，按 `by_quality` 排序）。
    pub skipped: Vec<SkippedColumn>,
}

/// 把列按 spec §2.2 / §2.3 归类。
pub fn rank_keyword_columns(
    stats: &[RosterColumnStats],
    policy: Option<&KeywordPolicyInput>,
) -> RankedColumns {
    let effective = resolve_policy(policy);
    rank_with_policy(stats, &effective)
}

/// 用一份**已生效**的策略做归类。
fn rank_with_policy(stats: &[RosterColumnStats], effective: &KeywordPolicy) -> RankedColumns {
    let mut usable: Vec<RosterColumnStats> = Vec::new();
    let mut skipped: Vec<(RosterColumnStats, KeywordSkipReasonCode)> = Vec::new();

    for item in stats {
        // 1. EMPTY：整列丢弃，既不推荐也不进 skipped（EMPTY 优先于 SERIAL）。
        if item.unique == 0 {
            continue;
        }
        // 2. SERIAL
        if is_serial_header(&item.header) {
            skipped.push((item.clone(), KeywordSkipReasonCode::Serial));
            continue;
        }
        // 3. SHORT_NUMERIC（早于号码类 / 姓名类归类）
        if item.all_numeric && item.max_digits as i64 <= effective.short_numeric_digits {
            skipped.push((item.clone(), KeywordSkipReasonCode::ShortNumeric));
            continue;
        }
        // 4. DATE（早于号码类 / 姓名类归类）
        if is_date_header(&item.header) {
            skipped.push((item.clone(), KeywordSkipReasonCode::Date));
            continue;
        }
        usable.push(item.clone());
    }

    let mut name: Vec<RosterColumnStats> = Vec::new();
    let mut id: Vec<RosterColumnStats> = Vec::new();
    let mut unique: Vec<RosterColumnStats> = Vec::new();
    let mut duplicates: Vec<RosterColumnStats> = Vec::new();

    for item in &usable {
        // 姓名优先：同时命中姓名与号码正则时归 name。
        if is_name_header(&item.header) {
            name.push(item.clone());
            continue;
        }
        if is_id_header(&item.header) {
            id.push(item.clone());
            continue;
        }
        if item.duplicate_groups > 0 {
            duplicates.push(item.clone());
            continue;
        }
        if item.max_length as i64 > effective.long_text_limit {
            // LONG_TEXT：被跳过，但列仍留在 usable 里（spec §2.3 / §6 C8）。
            skipped.push((item.clone(), KeywordSkipReasonCode::LongText));
            continue;
        }
        unique.push(item.clone());
    }

    usable.sort_by(by_quality);
    name.sort_by(by_quality);
    id.sort_by(by_quality);
    unique.sort_by(by_quality);
    duplicates.sort_by(by_quality);
    skipped.sort_by(|left, right| by_quality(&left.0, &right.0));

    RankedColumns {
        usable,
        name,
        id,
        unique,
        duplicates,
        skipped: skipped
            .into_iter()
            .map(|(stat, reason_code)| SkippedColumn {
                header: stat.header,
                reason_code,
            })
            .collect(),
    }
}

/* ------------------------------------------------------------------ *
 * 唯一入口
 * ------------------------------------------------------------------ */

/// 给出关键词推荐（spec §2）。
///
/// `policy` 省略时全部取默认值；给出时**逐字段覆盖**默认值，未给出的字段取默认值。
/// 返回值里的 `policy` 写的是**最终生效值**（已补齐默认值），不是调用方传入的原始对象。
pub fn recommend_keywords(
    stats: &[RosterColumnStats],
    policy: Option<&KeywordPolicyInput>,
) -> KeywordRecommendation {
    let effective = resolve_policy(policy);
    recommend_with_policy(stats, &effective)
}

/// 用一份**已生效**的策略做推荐。
pub fn recommend_with_policy(
    stats: &[RosterColumnStats],
    effective: &KeywordPolicy,
) -> KeywordRecommendation {
    let ranked = rank_with_policy(stats, effective);

    // 推荐列表：priority 按 id → name → unique 分组；quality 把三类合并后整体按质量排序。
    let mut pool: Vec<&RosterColumnStats> = match effective.numbering {
        Numbering::Quality => {
            let mut all: Vec<&RosterColumnStats> = ranked
                .id
                .iter()
                .chain(ranked.name.iter())
                .chain(ranked.unique.iter())
                .collect();
            all.sort_by(|left, right| by_quality(left, right));
            all
        }
        Numbering::Priority => ranked
            .id
            .iter()
            .chain(ranked.name.iter())
            .chain(ranked.unique.iter())
            .collect(),
    };

    // 重复列追加在末尾（两种 numbering 都一样）。
    if effective.include_duplicate_columns {
        pool.extend(ranked.duplicates.iter());
    }

    // maxColumns 是推荐列数的硬上限：先追加再截断。
    if let Some(limit) = effective.max_columns {
        pool.truncate(limit.max(0) as usize);
    }

    if !pool.is_empty() {
        let headers: Vec<String> = pool.iter().map(|item| item.header.clone()).collect();
        let count = headers.len();
        return KeywordRecommendation {
            headers,
            reason_code: KeywordReasonCode::Recommended,
            count,
            skipped: ranked.skipped,
            policy: effective.clone(),
        };
    }

    // 兜底：三类皆空但 usable 非空时，取 usable 里质量最好的一列。
    if let Some(first) = ranked.usable.first() {
        return KeywordRecommendation {
            headers: vec![first.header.clone()],
            reason_code: KeywordReasonCode::FallbackUnique,
            count: 1,
            skipped: ranked.skipped,
            policy: effective.clone(),
        };
    }

    KeywordRecommendation {
        headers: Vec::new(),
        reason_code: KeywordReasonCode::None,
        count: 0,
        skipped: ranked.skipped,
        policy: effective.clone(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn stat(index: usize, header: &str, unique: usize, max_length: usize) -> RosterColumnStats {
        RosterColumnStats {
            index,
            header: header.to_string(),
            non_empty: 10,
            unique,
            duplicate_groups: if unique == 10 { 0 } else { 1 },
            non_empty_rate: 1.0,
            all_numeric: false,
            max_digits: 0,
            max_length,
        }
    }

    #[test]
    fn name_pattern_follows_spec_examples() {
        assert!(is_name_header("Name"));
        assert!(is_name_header("name"));
        assert!(is_name_header("Full Name"));
        assert!(!is_name_header("Nickname"));
        assert!(!is_name_header("Names"));
        assert!(is_name_header("StudentName"));
        assert!(is_name_header("学生姓名"));
    }

    #[test]
    fn id_pattern_follows_spec_examples() {
        assert!(is_id_header("ID"));
        assert!(is_id_header("Id"));
        assert!(is_id_header("Student ID"));
        assert!(is_id_header("StudentID"));
        assert!(!is_id_header("Idea"));
        assert!(!is_id_header("Identity"));
        assert!(is_id_header("邮箱"));
    }

    #[test]
    fn serial_pattern_follows_spec_examples() {
        assert!(is_serial_header("Index"));
        assert!(is_serial_header("index"));
        assert!(!is_serial_header("Indexing"));
        assert!(is_serial_header("No"));
        assert!(is_serial_header("No."));
        assert!(!is_serial_header("Number"));
        assert!(is_serial_header("序号"));
    }

    #[test]
    fn date_pattern_is_substring_match() {
        assert!(is_date_header("Date"));
        assert!(is_date_header("Runtime"));
        assert!(is_date_header("Timeline"));
        assert!(is_date_header("出生日期"));
    }

    #[test]
    fn policy_defaults_are_used_when_missing() {
        let effective = resolve_policy(None);
        assert_eq!(effective.short_numeric_digits, 3);
        assert_eq!(effective.long_text_limit, 24);
        assert_eq!(effective.max_columns, None);
        assert!(!effective.include_duplicate_columns);
        assert_eq!(effective.numbering, Numbering::Priority);
    }

    #[test]
    fn policy_fields_are_overridden_one_by_one() {
        let input = KeywordPolicyInput {
            max_columns: Some(2.0),
            ..KeywordPolicyInput::default()
        };
        let effective = resolve_policy(Some(&input));
        assert_eq!(effective.max_columns, Some(2));
        assert_eq!(effective.short_numeric_digits, 3);
        assert_eq!(effective.long_text_limit, 24);
    }

    #[test]
    fn illegal_policy_values_fall_back() {
        let input = KeywordPolicyInput {
            short_numeric_digits: Some(-5.0),
            long_text_limit: Some(7.9),
            max_columns: Some(0.0),
            include_duplicate_columns: None,
            numbering: None,
        };
        let effective = resolve_policy(Some(&input));
        assert_eq!(effective.short_numeric_digits, 0);
        assert_eq!(effective.long_text_limit, 7);
        assert_eq!(effective.max_columns, None);
    }

    #[test]
    fn empty_columns_are_ignored_even_with_serial_header() {
        let stats = vec![RosterColumnStats {
            index: 0,
            header: "序号".to_string(),
            non_empty: 0,
            unique: 0,
            duplicate_groups: 0,
            non_empty_rate: 0.0,
            all_numeric: false,
            max_digits: 0,
            max_length: 0,
        }];
        let result = recommend_keywords(&stats, None);
        assert_eq!(result.reason_code, KeywordReasonCode::None);
        assert!(result.skipped.is_empty());
    }

    #[test]
    fn fallback_takes_the_best_usable_column() {
        let stats = vec![stat(0, "班级", 3, 2), stat(1, "小组", 6, 2)];
        let result = recommend_keywords(&stats, None);
        assert_eq!(result.reason_code, KeywordReasonCode::FallbackUnique);
        assert_eq!(result.headers, vec!["小组".to_string()]);
    }
}
