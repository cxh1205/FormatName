//! 领域数据类型（与 `packages/core-ts/src/types.ts` 同构）。
//!
//! 字段名一律 camelCase（`#[serde(rename_all = "camelCase")]`），
//! 两端的 JSON 结构必须逐字相同，一致性夹具就是靠这一点对齐的。

use serde::{Deserialize, Serialize};

/// 持久化结构版本。字段不兼容时据此迁移或丢弃旧状态。
pub const STATE_SCHEMA_VERSION: u32 = 2;

/// 六步工作流的步骤序号。状态机不可绕过，第 5 步完成映射确认才能进第 6 步。
pub type StepIndex = u8;

/// 文件名主体的长度上限（按 Unicode 码点）。
pub const MAX_NAME_CODEPOINTS: usize = 120;

/// 操作系统类型。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum OSKind {
    Windows,
    Macos,
    Linux,
}

/// 花名册来源。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum RosterSource {
    #[serde(rename = "xlsx")]
    Xlsx,
    #[serde(rename = "csv")]
    Csv,
    #[serde(rename = "clipboard-html")]
    ClipboardHtml,
    #[serde(rename = "clipboard-text")]
    ClipboardText,
}

/// 解析后的花名册。`rows` 不含表头行，每行长度等于 `headers.len()`。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RosterData {
    pub headers: Vec<String>,
    pub rows: Vec<Vec<String>>,
    pub source: RosterSource,
}

/// 格式编排中的一段：字段引用或分隔符。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormatSegment {
    pub id: String,
    pub kind: SegmentKind,
    pub value: String,
}

/// 格式段的两种类型。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum SegmentKind {
    Field,
    Separator,
}

impl SegmentKind {
    /// 段类型的稳定短名（生成段 id 用）。
    pub fn as_str(self) -> &'static str {
        match self {
            SegmentKind::Field => "field",
            SegmentKind::Separator => "sep",
        }
    }
}

/// 第 4 步的输入形态。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
pub enum FileSourceMode {
    PastedList,
    Folder,
}

/// 第 4 步的输入状态。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FileSourceState {
    pub mode: FileSourceMode,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub pasted_text: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub folder_path: Option<String>,
    pub entries: Vec<String>,
}

/// 第 4 步的文件项（列目录的返回项）。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FileEntry {
    /// 文件名（不含路径）。
    pub name: String,
    /// 字节数；拿不到时为 `None`。
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub size: Option<u64>,
}

/// 一条映射。`row_index` 为 -1 表示自定义名称。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MappingPair {
    pub file_name: String,
    pub row_index: i64,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub custom_name: Option<String>,
}

/// 工作流状态：持久化的核心。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkflowState {
    pub step: StepIndex,
    pub roster_fingerprint: String,
    pub roster: Option<RosterData>,
    pub selected_keywords: Vec<String>,
    pub format_segments: Vec<FormatSegment>,
    pub file_source: FileSourceState,
    pub mappings: Vec<MappingPair>,
    pub version: u32,
    pub revision: u64,
    pub updated_at: String,
}

/// 列的统计结果。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RosterColumnStats {
    pub index: usize,
    pub header: String,
    pub non_empty: usize,
    pub unique: usize,
    pub duplicate_groups: usize,
    pub non_empty_rate: f64,
    pub all_numeric: bool,
    pub max_digits: usize,
    pub max_length: usize,
}

/// 关键词推荐的阈值与开关。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct KeywordPolicy {
    pub short_numeric_digits: i64,
    pub long_text_limit: i64,
    pub max_columns: Option<i64>,
    pub include_duplicate_columns: bool,
    pub numbering: Numbering,
}

/// 推荐列的编号方式。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum Numbering {
    Priority,
    Quality,
}

impl Default for KeywordPolicy {
    fn default() -> Self {
        Self {
            short_numeric_digits: 3,
            long_text_limit: 24,
            max_columns: None,
            include_duplicate_columns: false,
            numbering: Numbering::Priority,
        }
    }
}

/// 关键词推荐的结论码。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "SCREAMING_SNAKE_CASE")]
pub enum KeywordReasonCode {
    Recommended,
    FallbackUnique,
    None,
}

/// 列被跳过的原因码。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "SCREAMING_SNAKE_CASE")]
pub enum KeywordSkipReasonCode {
    Serial,
    ShortNumeric,
    Date,
    LongText,
    Empty,
}

/// 被跳过的列与原因码。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SkippedColumn {
    pub header: String,
    pub reason_code: KeywordSkipReasonCode,
}

/// 关键词推荐结果。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct KeywordRecommendation {
    pub headers: Vec<String>,
    pub reason_code: KeywordReasonCode,
    pub count: usize,
    pub skipped: Vec<SkippedColumn>,
    pub policy: KeywordPolicy,
}

/// 第 5 步中单个文件的匹配状态。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum MatchStatus {
    Matched,
    Unmatched,
    Duplicate,
}

/// 文件名匹配的单条结果。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MatchResult {
    pub file_name: String,
    pub row_index: i64,
    pub status: MatchStatus,
    pub candidate_rows: Vec<usize>,
    pub matched_keywords: Vec<String>,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub new_name: Option<String>,
}

/// 重命名的单条动作。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenamePair {
    pub from: String,
    pub to: String,
}

/// 重名冲突的处理策略。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum ConflictPolicy {
    Suffix,
    Skip,
    Fail,
}

/// 计划中的问题码。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "SCREAMING_SNAKE_CASE")]
pub enum PlanProblemCode {
    Unmapped,
    EmptyTarget,
    ConflictSkipped,
    ConflictBlocked,
}

/// 计划中的一个问题。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PlanProblem {
    pub code: PlanProblemCode,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub file_name: Option<String>,
}

/// 一次重命名计划。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenamePlan {
    pub pairs: Vec<RenamePair>,
}

/// 单条重命名失败的原因码。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "SCREAMING_SNAKE_CASE")]
pub enum RenameFailureCode {
    SourceNotFound,
    TargetExists,
    PermissionDenied,
    InvalidName,
    IoError,
}

/// 单条重命名失败。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenameFailure {
    pub from: String,
    pub to: String,
    pub code: RenameFailureCode,
}

/// 重命名执行报告。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenameReport {
    pub renamed: usize,
    pub failures: Vec<RenameFailure>,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub manifest_path: Option<String>,
}

/// 工作流评估结果（规则也在引擎能力里）。
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkflowEvaluation {
    pub block_reason: Option<BlockReason>,
    pub can_advance: bool,
    pub furthest_reachable: StepIndex,
    pub clamped_step: StepIndex,
}

/// 推进被阻塞的原因码。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "SCREAMING_SNAKE_CASE")]
pub enum BlockReason {
    NoRoster,
    NoKeyword,
    NoFormatField,
    NoFiles,
    UnmappedFiles,
}
