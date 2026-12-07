//! `fmn map`：把文件对应到花名册行（第 5 步）。
//!
//! - `--auto`：用 `formatname_core::matching::match_files` 自动匹配；
//! - `--set 文件=行号`：手动指定行号（**0 起始**，与 README 一致）；
//! - `--custom 文件=新名字`：给文件指定自定义名（`rowIndex = -1`）；
//! - `--unmap 文件`：取消映射；
//! - `--clear`：清空全部映射；
//! - `--list`：列出当前映射。
//!
//! 映射写进状态并保存；文件名必须是单段（拒绝路径穿越）。

use std::collections::{HashMap, HashSet};

use formatname_core::matching::match_files;
use formatname_core::natural_sort::natural_sort_by;
use formatname_core::types::{MappingPair, MatchStatus, WorkflowState};
use serde_json::json;

use crate::commands::plan::{
    blocked_error, ensure_safe_name, not_found_error, step_prefix, usage_error,
};
use crate::context::{CliError, CmdResult, Context};

/// 自动匹配策略。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Strategy {
    /// 宽松：核心判定「命中」就采纳。
    Balanced,
    /// 严格：只有一个候选行、且只命中一个关键词才采纳。
    Strict,
}

/// 解析策略名。
fn strategy(ctx: &Context, value: Option<&str>) -> Result<Strategy, CliError> {
    match value.map(str::trim).unwrap_or("balanced") {
        "" | "balanced" => Ok(Strategy::Balanced),
        "strict" => Ok(Strategy::Strict),
        other => Err(usage_error(
            ctx,
            format!("不支持的匹配策略：{other}（可用：strict / balanced）"),
        )),
    }
}

/// 拆开 `文件=值`。
fn split_pair(ctx: &Context, raw: &str, flag: &str) -> Result<(String, String), CliError> {
    let Some((file_name, value)) = raw.split_once('=') else {
        return Err(usage_error(
            ctx,
            format!("{flag} 需要「文件=值」格式：{raw}"),
        ));
    };
    let file_name = file_name.trim().to_string();
    let value = value.trim().to_string();
    if file_name.is_empty() {
        return Err(usage_error(ctx, format!("{flag} 缺少文件名：{raw}")));
    }
    Ok((file_name, value))
}

/// 文件是否在清单里。
fn require_entry(ctx: &Context, entries: &[String], file_name: &str) -> Result<(), CliError> {
    if entries.iter().any(|name| name == file_name) {
        Ok(())
    } else {
        Err(not_found_error(ctx, format!("文件不在清单里：{file_name}")))
    }
}

/// 当前的映射（按文件名去重，后写覆盖先写）。
fn mapping_map(mappings: &[MappingPair]) -> HashMap<String, MappingPair> {
    let mut map = HashMap::new();
    for mapping in mappings {
        map.insert(mapping.file_name.clone(), mapping.clone());
    }
    map
}

/// `fmn map`：把文件对应到花名册行。
#[allow(clippy::too_many_arguments)]
pub fn run(
    ctx: &mut Context,
    auto: bool,
    strategy_value: Option<&str>,
    set: &[String],
    custom: &[String],
    unmap: &[String],
    clear: bool,
    list: bool,
) -> CmdResult {
    let state = ctx.state_or_empty();
    let entries = state.file_source.entries.clone();
    if entries.is_empty() {
        return Err(blocked_error(ctx, "NO_FILES", "fmn files --folder <目录>"));
    }

    let strategy = strategy(ctx, strategy_value)?;
    let mut mappings = mapping_map(&state.mappings);

    if clear {
        mappings.clear();
    }

    if auto {
        let Some(roster) = state.roster.as_ref() else {
            return Err(blocked_error(ctx, "NO_ROSTER", "fmn roster <文件>"));
        };
        if state.selected_keywords.is_empty() {
            return Err(blocked_error(ctx, "NO_KEYWORD", "fmn keywords --list"));
        }
        let results = match_files(
            &entries,
            Some(roster),
            &state.selected_keywords,
            &state.format_segments,
        );
        let mut next: HashMap<String, MappingPair> = HashMap::new();
        for result in &results {
            let accepted = result.status == MatchStatus::Matched
                && result.row_index >= 0
                && match strategy {
                    Strategy::Balanced => true,
                    Strategy::Strict => {
                        result.candidate_rows.len() == 1 && result.matched_keywords.len() == 1
                    }
                };
            if accepted {
                next.insert(
                    result.file_name.clone(),
                    MappingPair {
                        file_name: result.file_name.clone(),
                        row_index: result.row_index,
                        custom_name: None,
                    },
                );
            }
        }
        mappings = next;
    }

    for raw in set {
        let (file_name, value) = split_pair(ctx, raw, "--set")?;
        require_entry(ctx, &entries, &file_name)?;
        let row: i64 = value
            .parse()
            .map_err(|_| usage_error(ctx, format!("--set 的行号必须是 0 起的整数：{raw}")))?;
        if row < 0 {
            return Err(usage_error(
                ctx,
                format!("--set 的行号必须是 0 起的整数：{raw}"),
            ));
        }
        let total = state
            .roster
            .as_ref()
            .map(|roster| roster.rows.len())
            .unwrap_or(0);
        if row as usize >= total {
            return Err(not_found_error(
                ctx,
                format!("花名册里没有第 {row} 行（共 {total} 行，行号 0 起始）"),
            ));
        }
        mappings.insert(
            file_name.clone(),
            MappingPair {
                file_name,
                row_index: row,
                custom_name: None,
            },
        );
    }

    for raw in custom {
        let (file_name, value) = split_pair(ctx, raw, "--custom")?;
        require_entry(ctx, &entries, &file_name)?;
        if value.is_empty() {
            return Err(usage_error(
                ctx,
                format!("--custom 的新名字不能为空：{raw}"),
            ));
        }
        ensure_safe_name(ctx, &value)?;
        mappings.insert(
            file_name.clone(),
            MappingPair {
                file_name,
                row_index: -1,
                custom_name: Some(value),
            },
        );
    }

    for raw in unmap {
        let file_name = raw.trim().to_string();
        require_entry(ctx, &entries, &file_name)?;
        mappings.remove(&file_name);
    }

    // 输出顺序按文件名自然排序，与桌面端列表一致。
    let list_items: Vec<MappingPair> = natural_sort_by(
        &mappings.into_values().collect::<Vec<MappingPair>>(),
        |item| item.file_name.clone(),
    );

    let mut next_state: WorkflowState = ctx.state_or_empty();
    next_state.mappings = list_items.clone();
    next_state.step = next_state.step.max(5);
    ctx.save_state(&next_state)?;

    let mapped: HashSet<&str> = list_items
        .iter()
        .map(|item| item.file_name.as_str())
        .collect();
    let pending_files: Vec<String> = entries
        .iter()
        .filter(|name| !mapped.contains(name.as_str()))
        .cloned()
        .collect();

    let data = json!({
        "mapped": list_items.len(),
        "total": entries.len(),
        "pending": pending_files.len(),
        "pendingFiles": pending_files,
        "mappings": list_items,
    });

    let text = map_human(&list_items, &pending_files, list);
    ctx.print(data, || text);
    Ok(0)
}

/// 人类可读输出；`--list` 时逐条列出映射。
fn map_human(mappings: &[MappingPair], pending: &[String], list: bool) -> String {
    let mut lines = vec![format!(
        "{} 已映射 {} / {}",
        step_prefix(5),
        mappings.len(),
        mappings.len() + pending.len()
    )];
    if list {
        for item in mappings {
            let target = match &item.custom_name {
                Some(name) => format!("自定义「{name}」"),
                None => format!("第 {} 行", item.row_index),
            };
            lines.push(format!("  {} → {}", item.file_name, target));
        }
        for name in pending {
            lines.push(format!("  ? {name}"));
        }
    }
    lines.join("\n")
}
