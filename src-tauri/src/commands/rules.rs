//! 工作流规则：推进、重置与状态净化。
//!
//! 规则全部来自 `formatname_core::workflow_rules` 与 `formatname_core::state`。
//! **桌面端不再保留第二份 TS 规则实现**（AGENTS.md §1.11）。

use formatname_core::state::sanitize_state as core_sanitize_state;
use formatname_core::types::{FileSourceState, FormatSegment, RosterData, WorkflowState};
use formatname_core::workflow_rules::{
    evaluate as core_evaluate,
    reset_after_file_source_change as core_reset_after_file_source_change,
    reset_after_format_change as core_reset_after_format_change,
    reset_after_keyword_change as core_reset_after_keyword_change,
    reset_after_roster_change as core_reset_after_roster_change,
};
use serde_json::Value;

use super::CommandError;

/// 评估当前状态：阻塞原因、能否前进、最远可达与钳制后的步骤。
#[tauri::command]
pub fn evaluate(
    state: WorkflowState,
) -> Result<formatname_core::types::WorkflowEvaluation, CommandError> {
    Ok(core_evaluate(&state))
}

/// 换花名册后的重置（指纹相同返回 `null`）。
#[tauri::command]
pub fn reset_after_roster_change(
    state: WorkflowState,
    next: RosterData,
) -> Result<Option<WorkflowState>, CommandError> {
    Ok(core_reset_after_roster_change(&state, &next))
}

/// 改关键词后的重置。
#[tauri::command]
pub fn reset_after_keyword_change(
    state: WorkflowState,
    keywords: Vec<String>,
) -> Result<WorkflowState, CommandError> {
    Ok(core_reset_after_keyword_change(&state, &keywords))
}

/// 改格式后的重置。
#[tauri::command]
pub fn reset_after_format_change(
    state: WorkflowState,
    segments: Vec<FormatSegment>,
) -> Result<WorkflowState, CommandError> {
    Ok(core_reset_after_format_change(&state, &segments))
}

/// 换文件来源后的重置。
#[tauri::command]
pub fn reset_after_file_source_change(
    state: WorkflowState,
    file_source: FileSourceState,
) -> Result<WorkflowState, CommandError> {
    Ok(core_reset_after_file_source_change(&state, &file_source))
}

/// 净化状态：版本不符或内容非法时返回 `null`。
#[tauri::command]
pub fn sanitize_state(input: Value) -> Result<Option<WorkflowState>, CommandError> {
    Ok(core_sanitize_state(&input))
}
