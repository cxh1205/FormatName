//! `fmn uninstall`：移除 `fmn` 自己安装的文件与状态（**默认演练**，`--yes` 才执行）。
//!
//! 只删 `fmn` 自己创建的东西：
//! - `fmn skill install` 装出去的 skill 目录（靠安装标记文件确认）；
//! - `fmn` 自己的状态文件（与桌面端共享时**保留**，那是用户数据）。
//!
//! 绝不碰用户的文件、花名册与撤销用的 manifest。

use std::fs;
use std::path::PathBuf;

use serde_json::{Value, json};

use crate::commands::skill::{MARKER_FILE, install_record_path, read_install_records};
use crate::context::{CmdResult, Context};

/// `fmn uninstall`：移除自己安装的文件与状态。
pub fn run(ctx: &mut Context, dry_run: bool, yes: bool) -> CmdResult {
    let execute = yes && !dry_run;
    let mut removed: Vec<String> = Vec::new();
    let mut kept: Vec<String> = Vec::new();
    let mut targets: Vec<Value> = Vec::new();

    // 1) skill 安装副本：有安装标记才算「fmn 装的」。
    for path in read_install_records(&ctx.data_dir) {
        let dir = PathBuf::from(&path);
        if !dir.join(MARKER_FILE).is_file() {
            kept.push(format!("{path}（没有 fmn 安装标记，跳过）"));
            continue;
        }
        if execute {
            match fs::remove_dir_all(&dir) {
                Ok(()) => removed.push(path.clone()),
                Err(error) => kept.push(format!("{path}（删除失败：{error}）")),
            }
        }
        targets.push(json!({ "path": path, "kind": "skill", "action": "delete" }));
    }

    // 2) 状态文件：与桌面端共享时保留（那是用户数据）。
    let state_path = ctx.state_path.clone();
    let shared = ctx.state_source.as_str() == "app";
    if state_path.is_file() {
        if shared {
            kept.push(format!(
                "{}（与桌面端共享，保留）",
                state_path.to_string_lossy()
            ));
            targets.push(json!({
                "path": state_path.to_string_lossy(),
                "kind": "state",
                "action": "keep",
            }));
        } else {
            if execute {
                match fs::remove_file(&state_path) {
                    Ok(()) => removed.push(state_path.to_string_lossy().to_string()),
                    Err(error) => kept.push(format!(
                        "{}（删除失败：{error}）",
                        state_path.to_string_lossy()
                    )),
                }
            }
            targets.push(json!({
                "path": state_path.to_string_lossy(),
                "kind": "state",
                "action": "delete",
            }));
        }
    }

    // 3) 安装记录（fmn 自己的账本）。
    let record = install_record_path(&ctx.data_dir);
    if record.is_file() {
        if execute {
            match fs::remove_file(&record) {
                Ok(()) => removed.push(record.to_string_lossy().to_string()),
                Err(error) => {
                    kept.push(format!("{}（删除失败：{error}）", record.to_string_lossy()))
                }
            }
        }
        targets.push(json!({
            "path": record.to_string_lossy(),
            "kind": "record",
            "action": "delete",
        }));
    }

    // 4) manifest 是撤销用的用户数据，一律保留。
    let manifests = manifest_count(&ctx.data_dir);
    if manifests > 0 {
        kept.push(format!(
            "数据目录里的 {manifests} 份 manifest（撤销记录，保留）"
        ));
    }

    let data = json!({
        "dryRun": !execute,
        "removed": removed,
        "kept": kept,
        "targets": targets,
        "dataDir": ctx.data_dir.to_string_lossy(),
    });

    let mut lines: Vec<String> = Vec::new();
    if execute {
        lines.push(format!("已删除 {} 项：", removed.len()));
        for item in &removed {
            lines.push(format!("  {item}"));
        }
    } else {
        lines.push(format!("将删除 {} 项：", targets.len()));
        for target in &targets {
            if target.get("action").and_then(Value::as_str) == Some("delete") {
                lines.push(format!(
                    "  {}",
                    target.get("path").and_then(Value::as_str).unwrap_or("")
                ));
            }
        }
        lines.push("加 --yes 真正执行。".to_string());
    }
    if !kept.is_empty() {
        lines.push("保留：".to_string());
        for item in &kept {
            lines.push(format!("  {item}"));
        }
    }
    lines.push("fmn 可执行文件请手动删除。".to_string());

    let text = lines.join("\n");
    ctx.print(data, || text);
    Ok(0)
}

/// 数据目录里的 manifest 份数。
fn manifest_count(data_dir: &std::path::Path) -> usize {
    let Ok(entries) = fs::read_dir(data_dir) else {
        return 0;
    };
    entries
        .flatten()
        .filter(|entry| {
            entry
                .file_name()
                .to_str()
                .is_some_and(|name| name.starts_with("rename-manifest-"))
        })
        .count()
}
