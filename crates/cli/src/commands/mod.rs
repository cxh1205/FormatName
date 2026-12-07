//! 子命令实现。
//!
//! 每个命令的职责与选项见 `spec/cli-commands.json`。

pub mod app;
pub mod config;
pub mod doctor;
pub mod files;
pub mod format;
pub mod keywords;
pub mod map;
pub mod plan;
pub mod roster;
pub mod run;
pub mod skill;
pub mod status;
pub mod undo;
pub mod uninstall;
pub mod verify;

use crate::args::{Cli, Command};
use crate::context::{CmdResult, Context};

/// 分发到具体命令。
pub fn dispatch(cli: &Cli, ctx: &mut Context) -> CmdResult {
    match &cli.command {
        Command::Status => status::run(ctx),
        Command::Doctor => doctor::run(ctx),
        Command::App => app::run(ctx),
        Command::Config { action } => config::run(ctx, action.as_ref()),
        Command::Roster {
            file,
            sheet,
            delimiter,
            no_header,
        } => roster::run(
            ctx,
            file.as_deref(),
            sheet.as_deref(),
            delimiter.as_deref(),
            *no_header,
        ),
        Command::Keywords {
            list,
            suggest,
            explain,
            set,
            policy,
        } => keywords::run(
            ctx,
            *list,
            *suggest,
            *explain,
            set.as_deref(),
            policy.as_deref(),
        ),
        Command::Format {
            list,
            preset,
            custom,
        } => format::run(ctx, *list, preset.as_deref(), custom.as_deref()),
        Command::Files {
            folder,
            recursive,
            include,
            exclude,
            sort,
            paste_file,
            stdin,
        } => files::run(
            ctx,
            folder.as_deref(),
            *recursive,
            include,
            exclude,
            sort.as_deref(),
            paste_file.as_deref(),
            *stdin,
        ),
        Command::Map {
            auto,
            strategy,
            set,
            custom,
            unmap,
            clear,
            list,
        } => map::run(
            ctx,
            *auto,
            strategy.as_deref(),
            set,
            custom,
            unmap,
            *clear,
            *list,
        ),
        Command::Plan {
            on_conflict,
            report,
        } => plan::run(ctx, on_conflict.as_deref(), report.as_deref()),
        Command::Run {
            dry_run,
            yes,
            on_conflict,
            report,
        } => run::run(
            ctx,
            *dry_run,
            *yes,
            on_conflict.as_deref(),
            report.as_deref(),
        ),
        Command::Undo {
            manifest,
            dry_run,
            yes,
        } => undo::run(ctx, manifest.as_deref(), *dry_run, *yes),
        Command::Verify => verify::run(ctx),
        Command::Skill { action } => skill::run(ctx, action),
        Command::Completion { shell } => skill::completion(ctx, shell),
        Command::Uninstall { dry_run, yes } => uninstall::run(ctx, *dry_run, *yes),
    }
}
