//! `fmn files`：列出待重命名的文件（第 4 步）。
//!
//! 三种来源：
//! - `--folder <dir>`：列目录（`formatname_platform::listing::list_folder`）；
//! - `--paste-file <f>`：从文件读文件名清单（`file_list::parse_file_list`）；
//! - `--stdin`：从标准输入读文件名清单。
//!
//! 结果写进状态的 `fileSource`，并按工作流规则清掉第 5 步的映射
//! （换了文件来源，旧映射必然失效，见 AGENTS.md §5.3.5）。

use std::io::Read;
use std::path::PathBuf;

use formatname_core::file_list::parse_file_list;
use formatname_core::types::{FileSourceMode, FileSourceState, WorkflowState};
use formatname_core::workflow_rules;
use formatname_platform::listing::{ListOptions, SortOrder, list_folder};
use serde_json::{Value, json};

use crate::commands::plan::{not_found_error, step_prefix, usage_error};
use crate::context::{CliError, CmdResult, Context};

/// 解析排序方式（`natural` / `name` / `mtime` / `size`，默认 `natural`）。
fn sort_order(ctx: &Context, value: Option<&str>) -> Result<SortOrder, CliError> {
    match value.map(str::trim).unwrap_or("natural") {
        "" | "natural" => Ok(SortOrder::Natural),
        "name" => Ok(SortOrder::Name),
        "mtime" => Ok(SortOrder::Mtime),
        "size" => Ok(SortOrder::Size),
        other => Err(usage_error(
            ctx,
            format!("不支持的排序方式：{other}（可用：natural / name / mtime / size）"),
        )),
    }
}

/// 读一个文本文件（不存在 → 退出码 7）。
fn read_text_file(ctx: &Context, path: &str) -> Result<String, CliError> {
    let target = PathBuf::from(path);
    if !target.is_file() {
        return Err(not_found_error(ctx, format!("找不到文件：{path}")));
    }
    std::fs::read_to_string(&target)
        .map_err(|error| CliError::new("IO", format!("读文件失败：{error}")))
}

/// 读标准输入。
fn read_stdin() -> Result<String, CliError> {
    let mut text = String::new();
    std::io::stdin()
        .read_to_string(&mut text)
        .map_err(|error| CliError::new("IO", format!("读标准输入失败：{error}")))?;
    Ok(text)
}

/// 文件来源的摘要（写进 JSON）。
fn source_summary(source: &FileSourceState) -> Value {
    json!({
        "mode": match source.mode {
            FileSourceMode::Folder => "folder",
            FileSourceMode::PastedList => "pasted-list",
        },
        "folderPath": source.folder_path,
        "count": source.entries.len(),
        "entries": &source.entries,
    })
}

/// `fmn files`：列出待重命名的文件。
#[allow(clippy::too_many_arguments)]
pub fn run(
    ctx: &mut Context,
    folder: Option<&str>,
    recursive: bool,
    include: &[String],
    exclude: &[String],
    sort: Option<&str>,
    paste_file: Option<&str>,
    stdin: bool,
) -> CmdResult {
    let selected = [folder.is_some(), paste_file.is_some(), stdin]
        .iter()
        .filter(|flag| **flag)
        .count();
    if selected == 0 {
        return Err(usage_error(
            ctx,
            "必须指定 --folder <目录>、--paste-file <文件> 或 --stdin 其中之一",
        ));
    }
    if selected > 1 {
        return Err(usage_error(
            ctx,
            "--folder / --paste-file / --stdin 只能选一个",
        ));
    }

    let order = sort_order(ctx, sort)?;

    let source = if let Some(dir) = folder {
        let path = PathBuf::from(dir);
        if !path.is_dir() {
            return Err(not_found_error(ctx, format!("找不到目录：{dir}")));
        }
        let options = ListOptions {
            recursive,
            include: include.to_vec(),
            exclude: exclude.to_vec(),
            sort: order,
        };
        let listed = list_folder(&path, &options)
            .map_err(|error| CliError::new(error.code(), error.message()))?;
        let entries: Vec<String> = listed.iter().map(|item| item.name.clone()).collect();
        FileSourceState {
            mode: FileSourceMode::Folder,
            pasted_text: None,
            folder_path: Some(path.to_string_lossy().to_string()),
            entries,
        }
    } else if let Some(path) = paste_file {
        let text = read_text_file(ctx, path)?;
        let entries = parse_file_list(&text);
        FileSourceState {
            mode: FileSourceMode::PastedList,
            pasted_text: Some(text),
            folder_path: None,
            entries,
        }
    } else {
        let text = read_stdin()?;
        let entries = parse_file_list(&text);
        FileSourceState {
            mode: FileSourceMode::PastedList,
            pasted_text: Some(text),
            folder_path: None,
            entries,
        }
    };

    // 换了文件来源：清空映射，步骤回退到第 5 步（只回退、不自动前进）。
    let mut state: WorkflowState = ctx.state_or_empty();
    state = workflow_rules::reset_after_file_source_change(&state, &source);
    state.step = state.step.max(4);
    ctx.save_state(&state)?;

    let summary = source_summary(&source);
    let text = format!("{} 列出 {} 个文件", step_prefix(4), source.entries.len());
    ctx.print(summary, || text);
    Ok(0)
}
