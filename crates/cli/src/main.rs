//! `fmn` —— FormatName 命令行工具。
//!
//! 与桌面端共享同一套领域规则（`formatname-core`），状态文件也共用（`formatname-platform`）。

mod args;
mod commands;
mod context;
mod envelope;
mod messages;

use clap::Parser;

fn main() {
    let cli = args::Cli::parse();

    let mut ctx = match context::Context::load(&cli) {
        Ok(ctx) => ctx,
        Err(error) => {
            eprintln!("错误：{}", error.message);
            std::process::exit(envelope::exit_code_for(&error.code));
        }
    };

    let code = match commands::dispatch(&cli, &mut ctx) {
        Ok(code) => code,
        Err(error) => ctx.fail(&error),
    };
    std::process::exit(code);
}
