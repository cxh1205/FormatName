//! `fmn plan`：生成重命名计划（只读，不改盘）。
//!
//! 计划由 `formatname_core::rename_plan::build_rename_plan` 算出：
//! 核心只给 `pairs` 与 `problems`（问题项**只含** `code` + `fileName`），
//! 文案一律由本文件按 `spec/messages/*.json` 的码表映射（`ctx.message`）。
//!
//! 本模块同时提供其它命令共用的助手（就绪检查、冲突策略、报告落盘、
//! 路径穿越校验），避免同一套规则在多个命令里各写一遍。

use std::path::Path;

use formatname_core::fingerprint::roster_fingerprint;
use formatname_core::rename_plan::{RenamePlanResult, build_rename_plan};
use formatname_core::types::{ConflictPolicy, PlanProblemCode, RenamePair, WorkflowState};
use formatname_core::workflow_rules;
use serde_json::{Value, json};

use crate::context::{CliError, CmdResult, Context};

/// 步骤名前缀：`(n/6-步骤名)`。
pub(crate) fn step_prefix(step: u8) -> String {
    let title = match step {
        1 => "传花名册",
        2 => "选关键词",
        3 => "排新格式",
        4 => "列文件名",
        5 => "对旧名",
        6 => "改文件名",
        _ => "未命名",
    };
    format!("({step}/6-{title})")
}

/// 用法错误（退出码 2）。
pub(crate) fn usage_error(ctx: &Context, detail: impl AsRef<str>) -> CliError {
    CliError::new(
        "USAGE",
        format!("{}：{}", ctx.message("error", "USAGE"), detail.as_ref()),
    )
}

/// 目标不存在（退出码 7）。
pub(crate) fn not_found_error(ctx: &Context, detail: impl AsRef<str>) -> CliError {
    CliError::new(
        "NOT_FOUND",
        format!("{}：{}", ctx.message("error", "NOT_FOUND"), detail.as_ref()),
    )
}

/// 状态未就绪（退出码 3）。
pub(crate) fn blocked_error(ctx: &Context, code: &str, hint: &str) -> CliError {
    CliError::blocked(ctx.message("block", code), hint)
}

/// 解析冲突策略（`suffix` / `skip` / `fail`，默认 `suffix`）。
pub(crate) fn conflict_policy(
    ctx: &Context,
    value: Option<&str>,
) -> Result<ConflictPolicy, CliError> {
    match value.map(str::trim).unwrap_or("suffix") {
        "" | "suffix" => Ok(ConflictPolicy::Suffix),
        "skip" => Ok(ConflictPolicy::Skip),
        "fail" => Ok(ConflictPolicy::Fail),
        other => Err(usage_error(
            ctx,
            format!("不支持的冲突策略：{other}（可用：suffix / skip / fail）"),
        )),
    }
}

/// 冲突策略的短标识（写进 JSON 报告）。
pub(crate) fn policy_str(policy: ConflictPolicy) -> &'static str {
    match policy {
        ConflictPolicy::Suffix => "suffix",
        ConflictPolicy::Skip => "skip",
        ConflictPolicy::Fail => "fail",
    }
}

/// 检查执行计划所需的数据是否齐备。
///
/// 缺的是「前置步骤」→ 阻塞（退出码 3）并给出下一步命令；
/// 「有没有映射」不在这里判——那是计划里的问题项（退出码 4）。
pub(crate) fn require_ready(ctx: &Context, state: &WorkflowState) -> Result<(), CliError> {
    if !workflow_rules::has_roster(state) {
        return Err(blocked_error(ctx, "NO_ROSTER", "fmn roster <文件>"));
    }
    if state.selected_keywords.is_empty() {
        return Err(blocked_error(ctx, "NO_KEYWORD", "fmn keywords --list"));
    }
    if !workflow_rules::has_format_field(state) {
        return Err(blocked_error(
            ctx,
            "NO_FORMAT_FIELD",
            "fmn format --preset name_id",
        ));
    }
    if state.file_source.entries.is_empty() {
        return Err(blocked_error(ctx, "NO_FILES", "fmn files --folder <目录>"));
    }
    Ok(())
}

/// 按当前状态生成计划。
pub(crate) fn build_plan(state: &WorkflowState, policy: ConflictPolicy) -> RenamePlanResult {
    build_rename_plan(
        &state.file_source.entries,
        &state.mappings,
        state.roster.as_ref(),
        &state.format_segments,
        policy,
    )
}

/// 问题码 → 码表里的字符串。
pub(crate) fn problem_code_str(code: PlanProblemCode) -> &'static str {
    match code {
        PlanProblemCode::Unmapped => "UNMAPPED",
        PlanProblemCode::EmptyTarget => "EMPTY_TARGET",
        PlanProblemCode::ConflictSkipped => "CONFLICT_SKIPPED",
        PlanProblemCode::ConflictBlocked => "CONFLICT_BLOCKED",
    }
}

/// 问题项文案（走码表；冲突类要带上目标名）。
pub(crate) fn problem_message(ctx: &Context, code: PlanProblemCode, target: &str) -> String {
    let text = problem_code_str(code);
    match code {
        PlanProblemCode::ConflictSkipped | PlanProblemCode::ConflictBlocked => {
            ctx.message_with("problem", text, &[("target", target.to_string())])
        }
        _ => ctx.message("problem", text),
    }
}

/// 某个文件在计划里的原始目标名（冲突类问题要显示它）。
fn target_of(result: &RenamePlanResult, file_name: Option<&str>) -> String {
    let Some(name) = file_name else {
        return String::new();
    };
    result
        .targets
        .iter()
        .find(|item| item.file_name == name)
        .map(|item| item.raw_target.clone())
        .unwrap_or_default()
}

/// 计划 → JSON。
///
/// `problems` 里**只给** `code` 与 `fileName`（核心不产出文案）。
pub(crate) fn plan_to_json(
    result: &RenamePlanResult,
    state: &WorkflowState,
    policy: ConflictPolicy,
) -> Value {
    let fingerprint = state
        .roster
        .as_ref()
        .map(roster_fingerprint)
        .unwrap_or_default();
    let problems: Vec<Value> = result
        .problems
        .iter()
        .map(|problem| {
            json!({
                "code": problem_code_str(problem.code),
                "fileName": problem.file_name,
            })
        })
        .collect();
    json!({
        "pairs": &result.pairs,
        "problems": problems,
        "duplicateCount": result.duplicate_count,
        "targets": &result.targets,
        "onConflict": policy_str(policy),
        "rosterFingerprint": fingerprint,
        "count": result.pairs.len(),
    })
}

/// 计划 → 人类可读文本。
pub(crate) fn plan_human(ctx: &Context, result: &RenamePlanResult) -> String {
    let mut lines = vec![format!(
        "{} 计划 {} 条重命名",
        step_prefix(5),
        result.pairs.len()
    )];
    for pair in &result.pairs {
        lines.push(format!("  {} → {}", pair.from, pair.to));
    }
    if result.duplicate_count > 0 {
        lines.push(format!(
            "（{} 个文件因重名自动编号）",
            result.duplicate_count
        ));
    }
    if !result.problems.is_empty() {
        lines.push(format!("{} 个问题：", result.problems.len()));
        for problem in &result.problems {
            let target = target_of(result, problem.file_name.as_deref());
            lines.push(format!(
                "  {}：{}",
                problem.file_name.as_deref().unwrap_or("-"),
                problem_message(ctx, problem.code, &target)
            ));
        }
    }
    lines.join("\n")
}

/// 计划含问题时的错误（退出码 4）。
pub(crate) fn plan_problems_error(
    ctx: &Context,
    result: &RenamePlanResult,
    details: Value,
) -> CliError {
    let count = result.problems.len();
    CliError::new(
        "PLAN_PROBLEMS",
        ctx.message_with("error", "PLAN_PROBLEMS", &[("count", count.to_string())]),
    )
    .with_hint("fmn map --auto")
    .with_details(details)
}

/// 把 JSON 报告写到文件（`--report`）。
pub(crate) fn write_report(path: &str, data: &Value) -> Result<(), CliError> {
    let target = Path::new(path);
    if let Some(parent) = target
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
    {
        std::fs::create_dir_all(parent)
            .map_err(|error| CliError::new("IO", format!("创建报告目录失败：{error}")))?;
    }
    let text = serde_json::to_string_pretty(data).unwrap_or_default();
    std::fs::write(target, text)
        .map_err(|error| CliError::new("IO", format!("写报告失败：{error}")))
}

/// 拒绝路径穿越：文件名必须是单段，不含 `/` `\`、不是 `.` / `..`。
pub(crate) fn ensure_safe_name(ctx: &Context, name: &str) -> Result<(), CliError> {
    if name.is_empty() {
        return Err(usage_error(ctx, "文件名不能为空"));
    }
    if name == "." || name == ".." {
        return Err(usage_error(ctx, format!("文件名不合法：{name}")));
    }
    if name.contains('/') || name.contains('\\') {
        return Err(usage_error(
            ctx,
            format!("文件名必须是单段，不能含路径分隔符：{name}"),
        ));
    }
    Ok(())
}

/// 把「旧名 → 新名」同步进状态：文件清单与映射的键一起改。
///
/// 改完盘之后清单里的旧名就不存在了；不跟着改的话，
/// `verify` 会报「文件不存在」，再来一次 `plan` 也会全部变成未映射。
pub(crate) fn apply_renames(state: &mut WorkflowState, pairs: &[RenamePair]) {
    if pairs.is_empty() {
        return;
    }
    let map: std::collections::HashMap<&str, &str> = pairs
        .iter()
        .map(|pair| (pair.from.as_str(), pair.to.as_str()))
        .collect();
    let entries: Vec<String> = state
        .file_source
        .entries
        .iter()
        .map(|name| {
            map.get(name.as_str())
                .map(|target| (*target).to_string())
                .unwrap_or_else(|| name.clone())
        })
        .collect();
    state.file_source.entries = entries;
    for mapping in &mut state.mappings {
        if let Some(target) = map.get(mapping.file_name.as_str()) {
            mapping.file_name = (*target).to_string();
        }
    }
}

/// `fmn plan`：生成重命名计划但不执行。
pub fn run(ctx: &mut Context, on_conflict: Option<&str>, report: Option<&str>) -> CmdResult {
    let state = ctx.state_or_empty();
    require_ready(ctx, &state)?;
    let policy = conflict_policy(ctx, on_conflict)?;
    let result = build_plan(&state, policy);
    let data = plan_to_json(&result, &state, policy);

    if let Some(path) = report {
        write_report(path, &data)?;
    }

    let text = plan_human(ctx, &result);
    if !result.problems.is_empty() {
        if !ctx.json && !ctx.quiet {
            println!("{text}");
        }
        return Err(plan_problems_error(ctx, &result, data));
    }

    ctx.print(data, || text);
    Ok(0)
}
