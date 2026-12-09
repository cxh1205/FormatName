//! 第 5 步：文件名匹配。
//!
//! 规则全部来自 `formatname_core::matching`。

use formatname_core::matching::match_files as core_match_files;
use formatname_core::types::{FormatSegment, MatchResult, RosterData};

use super::CommandError;

/// 把文件与花名册行对应起来。
#[tauri::command]
pub fn match_files(
    entries: Vec<String>,
    roster: Option<RosterData>,
    keywords: Vec<String>,
    segments: Vec<FormatSegment>,
) -> Result<Vec<MatchResult>, CommandError> {
    Ok(core_match_files(
        &entries,
        roster.as_ref(),
        &keywords,
        &segments,
    ))
}
