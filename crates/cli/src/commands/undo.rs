//! `fmn undo`：依据 manifest 撤销上一次重命名（**默认演练**，`--yes` 才执行）。
//!
//! - `--manifest <path>`：指定 manifest；不给就用数据目录里最新的一份
//!   （`rename-manifest-<时间戳>.json`）；
//! - 撤销 = 把 manifest 里的 `from` / `to` 互换后再改名一遍；
//! - 目标（原名）已存在时由平台层拒绝，不覆盖。

use std::path::{Path, PathBuf};

use formatname_core::shell::{ShellKind, default_shell_for, generate_rename_commands};
use formatname_core::types::{OSKind, RenameFailure, RenamePair, WorkflowState};
use formatname_platform::data_dir::data_dir as platform_data_dir;
use formatname_platform::rename::{latest_manifest, read_manifest, undo_rename};
use serde_json::{Value, json};

use crate::commands::plan::{apply_renames, blocked_error, not_found_error, step_prefix};
use crate::commands::run::{failure_code_str, failure_message};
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

/// 撤销要用的目录：manifest 里记的优先，否则用状态里的。
fn folder_of(
    ctx: &Context,
    state: &WorkflowState,
    manifest_folder: Option<&str>,
) -> Result<PathBuf, CliError> {
    let folder = manifest_folder
        .map(str::trim)
        .filter(|path| !path.is_empty())
        .map(str::to_string)
        .or_else(|| {
            state
                .file_source
                .folder_path
                .as_ref()
                .map(|path| path.trim().to_string())
                .filter(|path| !path.is_empty())
        });
    let Some(folder) = folder else {
        return Err(blocked_error(ctx, "NO_FILES", "fmn files --folder <目录>"));
    };
    let path = PathBuf::from(&folder);
    if !path.is_dir() {
        return Err(not_found_error(ctx, format!("找不到目录：{folder}")));
    }
    Ok(path)
}

/// `fmn undo`：依据 manifest 撤销上一次重命名。
pub fn run(ctx: &mut Context, manifest: Option<&str>, dry_run: bool, yes: bool) -> CmdResult {
    let manifest_path = match manifest {
        Some(raw) => {
            let path = PathBuf::from(raw);
            if !path.is_file() {
                return Err(not_found_error(ctx, format!("找不到 manifest：{raw}")));
            }
            path
        }
        None => match latest_manifest(&ctx.data_dir)
            .or_else(|| latest_manifest(&platform_data_dir().path))
        {
            Some(path) => path,
            None => {
                return Err(not_found_error(
                    ctx,
                    "数据目录里没有 rename-manifest-*.json",
                ));
            }
        },
    };

    let manifest_data = read_manifest(&manifest_path)
        .map_err(|error| CliError::new(error.code(), error.message()))?;

    let state = ctx.state_or_empty();
    let folder = folder_of(ctx, &state, Some(&manifest_data.folder))?;

    // 真正改成功的是 `applied`；旧 manifest 没有这个字段时退回 `pairs`。
    let pairs: Vec<RenamePair> = manifest_data
        .applied
        .clone()
        .unwrap_or_else(|| manifest_data.pairs.clone());
    let reversed: Vec<RenamePair> = pairs
        .iter()
        .map(|pair| RenamePair {
            from: pair.to.clone(),
            to: pair.from.clone(),
        })
        .collect();
    let shell = default_shell_for(current_os());
    let commands = generate_rename_commands(&reversed, shell);
    let execute = yes && !dry_run;

    let mut payload = json!({
        "manifestPath": manifest_path.to_string_lossy().to_string(),
        "folder": folder.to_string_lossy().to_string(),
        "pairs": pairs,
        "dryRun": !execute,
    });

    if !execute {
        payload["shell"] = json!(shell_name(shell));
        payload["commands"] = json!(commands);
        let text = dry_run_human(&manifest_path, &reversed, &commands);
        ctx.print(payload, || text);
        return Ok(0);
    }

    let outcome = undo_rename(&ctx.data_dir, &folder, Some(&manifest_path))
        .map_err(|error| CliError::new(error.code(), error.message()))?;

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
    payload["renamed"] = json!(outcome.renamed);
    payload["failures"] = json!(failures);
    payload["dryRun"] = json!(false);

    // 撤销成功：文件名回到原名，状态里的清单与映射跟着改回去。
    let failed: std::collections::HashSet<&str> = outcome
        .failures
        .iter()
        .map(|failure| failure.from.as_str())
        .collect();
    let applied: Vec<RenamePair> = reversed
        .iter()
        .filter(|pair| !failed.contains(pair.from.as_str()))
        .cloned()
        .collect();
    let mut next_state: WorkflowState = ctx.state_or_empty();
    apply_renames(&mut next_state, &applied);
    ctx.save_state(&next_state)?;

    let failure_count = outcome.failures.len();
    let text = executed_human(ctx, outcome.renamed, &outcome.failures);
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
fn dry_run_human(manifest: &Path, reversed: &[RenamePair], commands: &str) -> String {
    let mut lines = vec![format!(
        "{} 演练：撤销 {} 条改名（未改盘）",
        step_prefix(6),
        reversed.len()
    )];
    lines.push(format!("manifest：{}", manifest.to_string_lossy()));
    for pair in reversed {
        lines.push(format!("  {} → {}", pair.from, pair.to));
    }
    if !commands.is_empty() {
        lines.push(String::new());
        lines.push("--- 命令（可粘贴到终端执行） ---".to_string());
        lines.push(commands.to_string());
    }
    lines.push("加 --yes 真正撤销。".to_string());
    lines.join("\n")
}

/// 执行后的输出。
fn executed_human(ctx: &Context, renamed: usize, failures: &[RenameFailure]) -> String {
    let mut lines = vec![format!("{} 已撤销 {} 个", step_prefix(6), renamed)];
    for failure in failures {
        lines.push(format!(
            "  {}：{}",
            failure.from,
            failure_message(ctx, failure)
        ));
    }
    lines.join("\n")
}
