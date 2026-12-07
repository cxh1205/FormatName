//! `fmn app`：已安装桌面版的路径、版本、数据目录与探测来源。
//!
//! 探测由 `formatname_platform::discovery::detect_app` 负责（平台差异只允许出现在
//! `crates/platform`），这里只做输出适配。

use serde_json::{Value, json};

use crate::commands::status::{app_info, app_line, cli_text};
use crate::context::{CmdResult, Context};
use crate::envelope::exit;
use crate::messages::Lang;

/// `fmn app`。
pub fn run(ctx: &mut Context) -> CmdResult {
    let mut data = app_info();
    if let Value::Object(map) = &mut data {
        map.insert("stateSource".to_string(), json!(ctx.meta.state_source));
    }

    let detected = data
        .get("detected")
        .and_then(Value::as_bool)
        .unwrap_or(false);
    let line = app_line(ctx, &data);
    let lang = ctx.lang;
    let path = data
        .get("path")
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_string();
    let version = data
        .get("version")
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_string();
    let app_data_dir = data
        .get("dataDir")
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_string();
    let source = data
        .get("source")
        .and_then(Value::as_str)
        .unwrap_or_default()
        .to_string();
    let state_source = ctx.meta.state_source.clone();

    let human = move || {
        let mut lines = vec![line];
        if detected {
            lines.push(format!("{}：{path}", cli_text(lang, "path")));
            lines.push(format!("{}：{version}", cli_text(lang, "version")));
            lines.push(format!("{}：{app_data_dir}", cli_text(lang, "data_dir")));
            lines.push(format!("{}：{source}", cli_text(lang, "detect_source")));
        } else {
            lines.push(match lang {
                Lang::En => {
                    "Hint: no desktop app detected; fmn uses its own data directory (use --data-dir to pick one)."
                        .to_string()
                }
                _ => "提示：未检测到桌面版，fmn 使用自己的数据目录（--data-dir 可显式指定）。".to_string(),
            });
        }
        lines.push(format!(
            "{}：{state_source}",
            cli_text(lang, "state_source")
        ));
        lines.join("\n")
    };

    ctx.print(data, human);
    Ok(exit::OK)
}
