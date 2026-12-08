//! `fmn run`：执行重命名（**默认演练**，`--yes` 才真正改盘）。
//!
//! - 默认（不带 `--yes`）：只打印计划与终端命令，不写盘；
//! - `--yes`：调用 `formatname_platform::rename::rename_files`（两阶段 + manifest）；
//! - 部分文件失败 → 退出码 5（`PARTIAL_FAILURE`）；
//! - 计划里有问题 → 退出码 4（`PLAN_PROBLEMS`），不执行。

use std::path::PathBuf;

use formatname_core::shell::{ShellKind, default_shell_for, generate_rename_commands};
use formatname_core::types::{OSKind, RenameFailure, RenameFailureCode, RenamePair, WorkflowState};
use formatname_platform::rename::rename_files;
use serde_json::{Value, json};

use crate::commands::plan::{
    apply_renames, build_plan, conflict_policy, ensure_safe_name, plan_human, plan_problems_error,
    plan_to_json, require_ready, step_prefix, write_report,
};
use crate::context::{CliError, CmdResult, Context};

/// 当前操作系统。
fn current_os() -> OSKind {
    if cfg!(target_os = "windows") {
        OSKind::Windows
    } else if cfg!(target_os = "macos") {
        OSKind::Macos
    } else {
        OSKind::Linux
    }
}

/// 失败码 → 码表里的字符串。
pub(crate) fn failure_code_str(code: RenameFailureCode) -> &'static str {
    match code {
        RenameFailureCode::SourceNotFound => "SOURCE_NOT_FOUND",
        RenameFailureCode::TargetExists => "TARGET_EXISTS",
        RenameFailureCode::PermissionDenied => "PERMISSION_DENIED",
        RenameFailureCode::InvalidName => "INVALID_NAME",
        RenameFailureCode::IoError => "IO_ERROR",
    }
}

/// 失败文案（走码表）。
pub(crate) fn failure_message(ctx: &Context, failure: &RenameFailure) -> String {
    let code = failure_code_str(failure.code);
    match failure.code {
        RenameFailureCode::SourceNotFound => {
            ctx.message_with("failure", code, &[("source", failure.from.clone())])
        }
        RenameFailureCode::TargetExists => {
            ctx.message_with("failure", code, &[("target", failure.to.clone())])
        }
        RenameFailureCode::PermissionDenied => {
            ctx.message_with("failure", code, &[("path", failure.from.clone())])
        }
        RenameFailureCode::InvalidName => {
            ctx.message_with("failure", code, &[("name", failure.to.clone())])
        }
        RenameFailureCode::IoError => {
            ctx.message_with("failure", code, &[("path", failure.from.clone())])
        }
    }
}

/// 执行需要真实目录。
fn folder_of(ctx: &Context, state: &WorkflowState) -> Result<PathBuf, CliError> {
    let Some(folder) = state
        .file_source
        .folder_path
        .as_ref()
        .map(|path| path.trim())
        .filter(|path| !path.is_empty())
    else {
        return Err(crate::commands::plan::blocked_error(
            ctx,
            "NO_FILES",
            "fmn files --folder <目录>",
        ));
    };
    let path = PathBuf::from(folder);
    if !path.is_dir() {
        return Err(crate::commands::plan::not_found_error(
            ctx,
            format!("找不到目录：{folder}"),
        ));
    }
    Ok(path)
}

/// `fmn run`：执行重命名。
pub fn run(
    ctx: &mut Context,
    dry_run: bool,
    yes: bool,
    on_conflict: Option<&str>,
    report: Option<&str>,
) -> CmdResult {
    let state = ctx.state_or_empty();
    require_ready(ctx, &state)?;
    let policy = conflict_policy(ctx, on_conflict)?;
    let result = build_plan(&state, policy);
    let plan_data = plan_to_json(&result, &state, policy);

    if let Some(path) = report {
        write_report(path, &plan_data)?;
    }

    let plan_text = plan_human(ctx, &result);
    if !result.problems.is_empty() {
        if !ctx.json && !ctx.quiet {
            println!("{plan_text}");
        }
        return Err(plan_problems_error(ctx, &result, plan_data));
    }

    let shell = default_shell_for(current_os());
    let commands = generate_rename_commands(&result.pairs, shell);
    let execute = yes && !dry_run;

    if !execute {
        let mut payload = plan_data.clone();
        payload["shell"] = json!(shell_name(shell));
        payload["commands"] = json!(commands);
        payload["dryRun"] = json!(true);
        let text = dry_run_human(&plan_text, &commands, result.pairs.len());
        ctx.print(payload, || text);
        return Ok(0);
    }

    // 真正执行：先拒绝路径穿越，再调平台层。
    for pair in &result.pairs {
        ensure_safe_name(ctx, &pair.from)?;
        ensure_safe_name(ctx, &pair.to)?;
    }
    let folder = folder_of(ctx, &state)?;
    let outcome = rename_files(&ctx.data_dir, &folder, &result.pairs)
        .map_err(|error| CliError::new(error.code(), error.message()))?;

    // 真正改成功的是「计划里没失败的那些」；失败的保持原名。
    let failed: std::collections::HashSet<&str> = outcome
        .failures
        .iter()
        .map(|failure| failure.from.as_str())
        .collect();
    let applied: Vec<RenamePair> = result
        .pairs
        .iter()
        .filter(|pair| !failed.contains(pair.from.as_str()))
        .cloned()
        .collect();

    let failures: Vec<Value> = outcome
        .failures
        .iter()
        .map(|failure| {
            json!({
                "from": failure.from,
                "to": failure.to,
                "code": failure_code_str(failure.code),
                "message": failure_message(ctx, failure),
            })
        })
        .collect();
    let manifest = outcome
        .manifest_path
        .as_ref()
        .map(|path| path.to_string_lossy().to_string());

    let mut payload = plan_data.clone();
    payload["renamed"] = json!(outcome.renamed);
    payload["failures"] = json!(failures);
    payload["manifestPath"] = json!(manifest);
    payload["dryRun"] = json!(false);
    payload["folder"] = json!(folder.to_string_lossy().to_string());

    if let Some(path) = report {
        write_report(path, &payload)?;
    }

    // 执行成功：把状态推进到第 6 步，并把改过的文件名同步回清单。
    let mut next_state: WorkflowState = ctx.state_or_empty();
    next_state.step = next_state.step.max(6);
    apply_renames(&mut next_state, &applied);
    ctx.save_state(&next_state)?;

    let failure_count = outcome.failures.len();
    let text = executed_human(ctx, outcome.renamed, &outcome.failures, manifest.as_deref());
    if failure_count > 0 {
        if !ctx.json && !ctx.quiet {
            println!("{text}");
        }
        let details = payload.clone();
        return Err(CliError::new(
            "PARTIAL_FAILURE",
            ctx.message_with(
                "error",
                "PARTIAL_FAILURE",
                &[("count", failure_count.to_string())],
            ),
        )
        .with_hint("fmn undo --yes")
        .with_details(details));
    }
    ctx.print(payload, || text);
    Ok(0)
}

/// shell 的短名。
fn shell_name(shell: ShellKind) -> &'static str {
    match shell {
        ShellKind::Powershell => "powershell",
        ShellKind::Cmd => "cmd",
        ShellKind::GitBash => "git-bash",
        ShellKind::MacosBash => "macos-bash",
        ShellKind::LinuxBash => "linux-bash",
    }
}

/// 演练时的输出。
fn dry_run_human(plan_text: &str, commands: &str, count: usize) -> String {
    let mut lines = vec![format!(
        "{} 演练：{} 条重命名（未改盘）",
        step_prefix(6),
        count
    )];
    if plan_text.is_empty() {
        lines.push("没有需要改名的文件。".to_string());
    } else {
        lines.push(plan_text.to_string());
    }
    if !commands.is_empty() {
        lines.push(String::new());
        lines.push("--- 命令（可粘贴到终端执行） ---".to_string());
        lines.push(commands.to_string());
    }
    lines.push("加 --yes 真正执行。".to_string());
    lines.join("\n")
}

/// 执行后的输出。
fn executed_human(
    ctx: &Context,
    renamed: usize,
    failures: &[RenameFailure],
    manifest: Option<&str>,
) -> String {
    let mut lines = vec![format!("{} 成功重命名 {} 个", step_prefix(6), renamed)];
    for failure in failures {
        lines.push(format!(
            "  {}：{}",
            failure.from,
            failure_message(ctx, failure)
        ));
    }
    match manifest {
        Some(path) => lines.push(format!("manifest：{path}")),
        None => lines.push("manifest：未生成".to_string()),
    }
    lines.join("\n")
}
