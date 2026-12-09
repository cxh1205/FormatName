//! 第 3 步：命名格式。
//!
//! 规则全部来自 `formatname_core`：默认格式、可读描述与新名预览。

use formatname_core::naming::{
    build_name_previews as core_build_name_previews,
    default_format_segments as core_default_format_segments,
    describe_format as core_describe_format,
};
use formatname_core::types::{FormatSegment, RosterData};

use super::CommandError;

/// 默认格式：关键字按优先级用下划线连接。
#[tauri::command]
pub fn default_format_segments(keywords: Vec<String>) -> Result<Vec<FormatSegment>, CommandError> {
    Ok(core_default_format_segments(&keywords))
}

/// 格式的可读描述（如「{姓名}_{学号}」）。
#[tauri::command]
pub fn describe_format(segments: Vec<FormatSegment>) -> Result<String, CommandError> {
    Ok(core_describe_format(&segments))
}

/// 新名预览（只算名字，不改盘）。
#[derive(Debug, Clone, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NamePreviewRow {
    pub row_index: usize,
    pub new_name: String,
    pub duplicate: bool,
}

/// 预览结果。
#[derive(Debug, Clone, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct NamePreviews {
    pub rows: Vec<NamePreviewRow>,
    pub duplicate_groups: usize,
}

/// 按当前格式给花名册生成新名字预览。
#[tauri::command]
pub fn build_name_previews(
    roster: RosterData,
    segments: Vec<FormatSegment>,
    limit: Option<usize>,
) -> Result<NamePreviews, CommandError> {
    let preview = core_build_name_previews(&roster, &segments, limit.unwrap_or(8));
    Ok(NamePreviews {
        rows: preview
            .rows
            .into_iter()
            .map(|row| NamePreviewRow {
                row_index: row.row_index,
                new_name: row.new_name,
                duplicate: row.duplicate,
            })
            .collect(),
        duplicate_groups: preview.duplicate_groups,
    })
}
