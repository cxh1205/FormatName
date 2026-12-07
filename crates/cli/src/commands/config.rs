//! `fmn config`：数据目录与状态文件路径（默认），或完整状态 JSON（`show`）。
//!
//! 字段名沿用旧 CLI（`upgrade/baseline/cli-legacy-config.json`）：
//! `version` 与 `state` 不改名；`configPath` 由 `meta.dataDir` 承担。

use serde_json::json;

use crate::args::ConfigAction;
use crate::commands::status::cli_text;
use crate::context::{CmdResult, Context};
use crate::envelope::exit;

/// `fmn config [path|show]`。
pub fn run(ctx: &mut Context, action: Option<&ConfigAction>) -> CmdResult {
    match action {
        Some(ConfigAction::Show) => show(ctx),
        Some(ConfigAction::Path) | None => path(ctx),
    }
}

/// `fmn config path`：打印数据目录与状态文件路径。
fn path(ctx: &mut Context) -> CmdResult {
    let lock = formatname_platform::data_dir::lock_file(&ctx.data_dir);
    let data = json!({
        "dataDir": ctx.meta.data_dir,
        "stateFile": ctx.state_path.to_string_lossy(),
        "lockFile": lock.to_string_lossy(),
        "stateSource": ctx.meta.state_source,
    });

    let lang = ctx.lang;
    let data_dir = ctx.meta.data_dir.clone();
    let state_file = ctx.state_path.to_string_lossy().to_string();
    let lock_file = lock.to_string_lossy().to_string();
    let state_source = ctx.meta.state_source.clone();

    let human = move || {
        [
            format!("{}：{data_dir}", cli_text(lang, "data_dir")),
            format!("{}：{state_file}", cli_text(lang, "state_file")),
            format!("{}：{lock_file}", cli_text(lang, "lock_file")),
            format!("{}：{state_source}", cli_text(lang, "state_source")),
        ]
        .join("\n")
    };

    ctx.print(data, human);
    Ok(exit::OK)
}

/// `fmn config show`：打印完整状态 JSON。
fn show(ctx: &mut Context) -> CmdResult {
    let state = ctx.state_or_empty();
    let data = json!({
        "version": state.version,
        "state": state,
        "dataDir": ctx.meta.data_dir,
        "stateFile": ctx.state_path.to_string_lossy(),
        "stateSource": ctx.meta.state_source,
    });

    let text = serde_json::to_string_pretty(&data).unwrap_or_default();
    let human = move || text;

    ctx.print(data, human);
    Ok(exit::OK)
}
