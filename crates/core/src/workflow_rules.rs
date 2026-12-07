//! 六步工作流状态机的纯规则（spec/workflow-rules.md，唯一权威）。
//!
//! 本模块只做纯计算：不修改入参、不读文件、不依赖平台 API。
//!
//! 硬约束：
//! - 零文件 IO、零平台 API、零按目标操作系统分支的条件编译；
//! - **只返回码**（`BlockReason`），不产出任何文案（文案由外壳按 `spec/messages/*.json` 映射）；
//! - 重置**只回退、不自动前进**（第 1 步确认新花名册落到第 2 步是唯一例外）。
//!
//! 与 `packages/core-ts/src/workflowRules.ts` 逐字等价，对应夹具
//! `spec/conformance/workflow-rules.json`。

use std::collections::HashSet;

use crate::fingerprint::roster_fingerprint;
use crate::text::trim_whitespace;
use crate::types::{
    BlockReason, FileSourceState, FormatSegment, RosterData, SegmentKind, StepIndex,
    WorkflowEvaluation, WorkflowState,
};

/// 花名册是否算“有效”：至少有一行数据（有表头没数据行也算没有）。
pub fn has_roster(state: &WorkflowState) -> bool {
    match &state.roster {
        Some(roster) => !roster.rows.is_empty(),
        None => false,
    }
}

/// 全部文件是否都已映射（自定义名称 `row_index = -1` 也算已映射）。
///
/// 只比对**文件名**（精确相等，大小写敏感），不比对行号；
/// `mappings` 里多余的项不影响结果；`entries` 为空时一律 `false`。
pub fn all_files_mapped(state: &WorkflowState) -> bool {
    let entries = &state.file_source.entries;
    if entries.is_empty() {
        return false;
    }
    let mapped: HashSet<&str> = state
        .mappings
        .iter()
        .map(|pair| pair.file_name.as_str())
        .collect();
    entries.iter().all(|name| mapped.contains(name.as_str()))
}

/// 格式编排是否至少含一个字段。只有分隔符的格式无法生成名字。
///
/// 字段段的 `value` 先按空白集 trim 再判空：只含空白字符的字段段**不算**字段。
pub fn has_format_field(state: &WorkflowState) -> bool {
    state.format_segments.iter().any(|segment| {
        segment.kind == SegmentKind::Field && !trim_whitespace(&segment.value).is_empty()
    })
}

/// 从第 `from` 步前进到 `from + 1` 的阻塞原因**码**；`None` 表示可以前进。
///
/// 每一步只检查自己的那一个条件，不连带检查前序步骤；前序缺数据由
/// [`furthest_reachable_step`] / [`clamp_step_to_data`] 表达。
/// 第 6 步没有下一步，恒为 `None`；非 1–6 的入参同样没有阻塞可言。
pub fn advance_block_reason(state: &WorkflowState, from: StepIndex) -> Option<BlockReason> {
    match from {
        1 => {
            if has_roster(state) {
                None
            } else {
                Some(BlockReason::NoRoster)
            }
        }
        2 => {
            if !state.selected_keywords.is_empty() {
                None
            } else {
                Some(BlockReason::NoKeyword)
            }
        }
        3 => {
            if has_format_field(state) {
                None
            } else {
                Some(BlockReason::NoFormatField)
            }
        }
        4 => {
            if !state.file_source.entries.is_empty() {
                None
            } else {
                Some(BlockReason::NoFiles)
            }
        }
        5 => {
            if all_files_mapped(state) {
                None
            } else {
                Some(BlockReason::UnmappedFiles)
            }
        }
        _ => None,
    }
}

/// 便捷判断：第 `from` 步能否前进（只问这一步自己的条件）。
pub fn can_advance(state: &WorkflowState, from: StepIndex) -> bool {
    advance_block_reason(state, from).is_none()
}

/// 第 `from` 步的下一步；第 6 步返回 `None`。
pub fn next_step_of(from: StepIndex) -> Option<StepIndex> {
    if from >= 6 { None } else { Some(from + 1) }
}

/// 数据最多能连续推进到第几步。
///
/// 顶部导航据此决定「可以直接点过去」的范围。
///
/// **不会把当前步骤压低**：返回 `max(cursor, state.step)`。
pub fn furthest_reachable_step(state: &WorkflowState) -> StepIndex {
    let mut cursor: StepIndex = 1;
    while cursor < 6 {
        if advance_block_reason(state, cursor).is_some() {
            break;
        }
        cursor += 1;
    }
    if cursor > state.step {
        cursor
    } else {
        state.step
    }
}

/// 一次算完四个派生字段：不修改 `state`，也不写回任何字段。
///
/// 第 6 步 `block_reason == None` 只表示「没有阻塞」，**不表示**「可以前进」：
/// 第 6 步的 `can_advance` 恒为 `false`。
pub fn evaluate(state: &WorkflowState) -> WorkflowEvaluation {
    let block_reason = advance_block_reason(state, state.step);
    WorkflowEvaluation {
        can_advance: state.step < 6 && block_reason.is_none(),
        block_reason,
        furthest_reachable: furthest_reachable_step(state),
        clamped_step: clamp_step_to_data(state),
    }
}

/// 重置步骤：`min(state.step, target)`。
///
/// 重置**只回退、不自动前进**：用户正停在被改动的步骤上时保持不动，不被弹走。
fn reset_step(state: &WorkflowState, target: StepIndex) -> StepIndex {
    if state.step > target {
        target
    } else {
        state.step
    }
}

/// 启动恢复时把步骤钳制到数据支持的范围内。
///
/// 状态文件可能被手改、可能是旧版本残留（`step = 5` 但花名册是空的）。
/// 这里保证恢复后不会停在一个没有数据支撑的步骤上。
///
/// **第一个缺口即返回**；`cap(target) = min(state.step, target)`，只降不升；
/// 没有花名册时无条件回到第 1 步。
pub fn clamp_step_to_data(state: &WorkflowState) -> StepIndex {
    let cap = |target: StepIndex| -> StepIndex {
        if state.step > target {
            target
        } else {
            state.step
        }
    };
    if !has_roster(state) {
        return 1;
    }
    if state.selected_keywords.is_empty() {
        return cap(2);
    }
    if !has_format_field(state) {
        return cap(3);
    }
    if state.file_source.entries.is_empty() {
        return cap(4);
    }
    if !all_files_mapped(state) {
        return cap(5);
    }
    state.step
}

/// 第 1 步替换花名册：清空第 2–6 步的派生状态，步骤落到第 2 步。
///
/// 指纹相同 → 返回 `None`，调用方据此判断「没换花名册」，**不得**当成失败。
/// 文件清单保留——它不属于花名册的派生数据。
/// 「只回退、不自动前进」的唯一例外就是这里：确认新花名册后落到第 2 步。
pub fn reset_after_roster_change(
    state: &WorkflowState,
    next: &RosterData,
) -> Option<WorkflowState> {
    let fingerprint = roster_fingerprint(next);
    if fingerprint == state.roster_fingerprint {
        return None;
    }
    let mut new_state = state.clone();
    new_state.step = 2;
    new_state.roster = Some(next.clone());
    new_state.roster_fingerprint = fingerprint;
    new_state.selected_keywords = Vec::new();
    new_state.format_segments = Vec::new();
    new_state.mappings = Vec::new();
    new_state.file_source = state.file_source.clone();
    Some(new_state)
}

/// 第 2 步改关键词：清空第 3 步的格式（格式里引用的列可能已被取消勾选）。
///
/// **映射保留**：映射只在花名册被替换或文件来源被更换时清空（spec §7.6）。
pub fn reset_after_keyword_change(state: &WorkflowState, keywords: &[String]) -> WorkflowState {
    let mut new_state = state.clone();
    new_state.step = reset_step(state, 3);
    new_state.selected_keywords = keywords.to_vec();
    new_state.format_segments = Vec::new();
    new_state.mappings = state.mappings.clone();
    new_state.file_source = state.file_source.clone();
    new_state
}

/// 第 3 步改格式：只替换格式段，其余全部保留。
///
/// 新文件名会按新格式重算，「文件名 → 花名册行」的映射关系本身没有失效，
/// 所以文件清单与映射都保留。
pub fn reset_after_format_change(
    state: &WorkflowState,
    segments: &[FormatSegment],
) -> WorkflowState {
    let mut new_state = state.clone();
    new_state.step = reset_step(state, 4);
    new_state.format_segments = segments.to_vec();
    new_state.mappings = state.mappings.clone();
    new_state.file_source = state.file_source.clone();
    new_state
}

/// 第 4 步更换文件来源：清空第 5 步的映射（文件都换了，旧的对应关系必然失效）。
///
/// 关键词与格式保留：它们与文件名无关。
pub fn reset_after_file_source_change(
    state: &WorkflowState,
    file_source: &FileSourceState,
) -> WorkflowState {
    let mut new_state = state.clone();
    new_state.step = reset_step(state, 5);
    new_state.selected_keywords = state.selected_keywords.clone();
    new_state.format_segments = state.format_segments.clone();
    new_state.file_source = file_source.clone();
    new_state.mappings = Vec::new();
    new_state
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::types::{MappingPair, RosterSource};

    fn roster() -> RosterData {
        RosterData {
            headers: vec!["姓名".to_string(), "学号".to_string()],
            rows: vec![vec!["张三".to_string(), "01".to_string()]],
            source: RosterSource::Csv,
        }
    }

    fn state(step: StepIndex) -> WorkflowState {
        WorkflowState {
            step,
            roster_fingerprint: "a4187023:1".to_string(),
            roster: Some(roster()),
            selected_keywords: vec!["姓名".to_string()],
            format_segments: vec![FormatSegment {
                id: "f1".to_string(),
                kind: SegmentKind::Field,
                value: "姓名".to_string(),
            }],
            file_source: FileSourceState {
                mode: crate::types::FileSourceMode::PastedList,
                pasted_text: Some("张三.docx".to_string()),
                folder_path: None,
                entries: vec!["张三.docx".to_string()],
            },
            mappings: vec![MappingPair {
                file_name: "张三.docx".to_string(),
                row_index: 0,
                custom_name: None,
            }],
            version: crate::types::STATE_SCHEMA_VERSION,
            revision: 1,
            updated_at: "2026-02-03T04:05:06.000Z".to_string(),
        }
    }

    /// 阻塞原因只返回**码**：第 6 步与非 1–6 的入参恒为 `None`。
    #[test]
    fn block_reason_is_a_code_only() {
        let mut data = state(6);
        assert_eq!(advance_block_reason(&data, 6), None);
        assert_eq!(advance_block_reason(&data, 0), None);
        assert_eq!(advance_block_reason(&data, 7), None);

        data.roster = None;
        assert_eq!(advance_block_reason(&data, 1), Some(BlockReason::NoRoster));
    }

    /// 第 4 步的两种模式返回**同一个**码 `NO_FILES`（细分文案由外壳决定）。
    #[test]
    fn no_files_is_the_same_code_for_both_modes() {
        let mut data = state(4);
        data.file_source.entries.clear();
        assert_eq!(advance_block_reason(&data, 4), Some(BlockReason::NoFiles));
        data.file_source.mode = crate::types::FileSourceMode::Folder;
        assert_eq!(advance_block_reason(&data, 4), Some(BlockReason::NoFiles));
    }

    /// 自定义名称（`row_index = -1`）也算已映射。
    #[test]
    fn custom_name_counts_as_mapped() {
        let mut data = state(5);
        data.mappings[0].row_index = -1;
        data.mappings[0].custom_name = Some("自定义名称".to_string());
        assert!(all_files_mapped(&data));
        assert_eq!(advance_block_reason(&data, 5), None);
    }

    /// 重置只回退、不自动前进。
    #[test]
    fn reset_never_advances() {
        let data = state(2);
        let after = reset_after_keyword_change(&data, &["学号".to_string()]);
        assert_eq!(after.step, 2);

        let data = state(6);
        let after = reset_after_keyword_change(&data, &["学号".to_string()]);
        assert_eq!(after.step, 3);
    }

    /// 映射只在花名册被替换或文件来源被更换时清空（spec §7.6）。
    #[test]
    fn mappings_survive_keyword_and_format_changes() {
        let data = state(5);
        let after = reset_after_keyword_change(&data, &["学号".to_string()]);
        assert_eq!(after.mappings, data.mappings);
        assert!(after.format_segments.is_empty());

        let after = reset_after_format_change(&data, &[]);
        assert_eq!(after.mappings, data.mappings);
        assert_eq!(after.file_source.entries, data.file_source.entries);
    }

    /// 花名册被替换 → 步骤落到第 2 步、清空映射、保留文件来源。
    #[test]
    fn roster_change_clears_derived_state_but_keeps_file_source() {
        let data = state(5);
        let mut next = roster();
        next.rows = vec![vec!["李四".to_string(), "02".to_string()]];
        let after = reset_after_roster_change(&data, &next).expect("指纹变化时应返回新状态");
        assert_eq!(after.step, 2);
        assert!(after.selected_keywords.is_empty());
        assert!(after.format_segments.is_empty());
        assert!(after.mappings.is_empty());
        assert_eq!(after.file_source.entries, data.file_source.entries);
    }
}
