//! 第 6 步：重命名计划与终端命令。
//!
//! 规则全部来自 `formatname_core`（计划与 shell 命令）。

use formatname_core::rename_plan::AssignedTarget;
use formatname_core::rename_plan::build_rename_plan as core_build_rename_plan;
use formatname_core::shell::{
    ShellKind, generate_list_commands as core_generate_list_commands,
    generate_rename_commands as core_generate_rename_commands,
};
use formatname_core::types::{
    ConflictPolicy, FormatSegment, MappingPair, PlanProblem, RenamePair, RosterData,
};
use serde::Serialize;

use super::CommandError;

/// 重命名计划。
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RenamePlanResult {
    pub pairs: Vec<RenamePair>,
    pub problems: Vec<PlanProblem>,
    pub duplicate_count: usize,
    /// 与 entries 一一对应的目标名分配结果（供界面展示，不参与一致性断言）。
    pub targets: Vec<AssignedTarget>,
}

/// 冲突策略。
fn parse_policy(value: Option<&str>) -> Result<ConflictPolicy, CommandError> {
    match value {
        None | Some("suffix") => Ok(ConflictPolicy::Suffix),
        Some("skip") => Ok(ConflictPolicy::Skip),
        Some("fail") => Ok(ConflictPolicy::Fail),
        Some(other) => Err(CommandError::new(
            "INVALID_INPUT",
            format!("不支持的冲突策略：{other}"),
        )),
    }
}

/// 生成重命名计划。
#[tauri::command]
pub fn build_rename_plan(
    entries: Vec<String>,
    mappings: Vec<MappingPair>,
    roster: Option<RosterData>,
    segments: Vec<FormatSegment>,
    on_conflict: Option<String>,
) -> Result<RenamePlanResult, CommandError> {
    let policy = parse_policy(on_conflict.as_deref())?;
    let result = core_build_rename_plan(&entries, &mappings, roster.as_ref(), &segments, policy);
    Ok(RenamePlanResult {
        pairs: result.pairs,
        problems: result.problems,
        duplicate_count: result.duplicate_count,
        targets: result
            .targets
            .into_iter()
            .map(|item| AssignedTarget {
                file_name: item.file_name,
                target: item.target,
                raw_target: item.raw_target,
                duplicate_index: item.duplicate_index,
            })
            .collect(),
    })
}

/// 解析 shell 种类。
fn parse_shell(value: &str) -> Result<ShellKind, CommandError> {
    match value {
        "powershell" => Ok(ShellKind::Powershell),
        "cmd" => Ok(ShellKind::Cmd),
        "git-bash" => Ok(ShellKind::GitBash),
        "macos-bash" => Ok(ShellKind::MacosBash),
        "linux-bash" => Ok(ShellKind::LinuxBash),
        other => Err(CommandError::new(
            "INVALID_INPUT",
            format!("不支持的 shell：{other}"),
        )),
    }
}

/// 生成重命名的终端命令。
#[tauri::command]
pub fn generate_rename_commands(
    pairs: Vec<RenamePair>,
    shell: String,
) -> Result<String, CommandError> {
    Ok(core_generate_rename_commands(&pairs, parse_shell(&shell)?))
}

/// 生成列目录的终端命令。
#[tauri::command]
pub fn generate_list_commands(
    shell: String,
    clipboard: Option<bool>,
) -> Result<String, CommandError> {
    Ok(core_generate_list_commands(
        parse_shell(&shell)?,
        clipboard.unwrap_or(false),
    ))
}
