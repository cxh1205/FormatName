//! 执行重命名，并把本次计划与结果写成 manifest。
//!
//! 采用两阶段改名：先把源文件改成临时名，再改成目标名。
//! 这样 `a → b`、`b → a` 这种互换不会互相覆盖，也避免部分失败后文件处于半改状态。

use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};

use serde::{Deserialize, Serialize};
use tauri::AppHandle;

use crate::state;

#[derive(Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenamePair {
    pub from: String,
    pub to: String,
}

#[derive(Debug, Deserialize)]
pub struct RenamePlan {
    pub pairs: Vec<RenamePair>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RenameFailure {
    pub from: String,
    pub to: String,
    pub reason: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RenameReport {
    pub renamed: u32,
    pub failures: Vec<RenameFailure>,
    pub manifest_path: Option<String>,
}

/// manifest 的结构：出问题时可据此人工回滚。
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct RenameManifest<'a> {
    folder: &'a str,
    executed_at: u64,
    renamed: u32,
    pairs: &'a [RenamePair],
    failures: &'a [RenameFailure],
}

/// 文件名必须是不含路径的单段，防止借映射写到目录外。
fn safe_name(name: &str) -> Result<&str, String> {
    let trimmed = name.trim();
    if trimmed.is_empty() {
        return Err("文件名不能为空".to_string());
    }
    if trimmed.contains('/') || trimmed.contains('\\') {
        return Err("文件名不能包含路径分隔符".to_string());
    }
    if trimmed == "." || trimmed == ".." {
        return Err("非法文件名".to_string());
    }
    Ok(trimmed)
}

fn write_manifest(
    app: &AppHandle,
    folder: &str,
    renamed: u32,
    plan: &RenamePlan,
    failures: &[RenameFailure],
) -> Option<String> {
    let dir = state::resolve_data_dir(app);
    if fs::create_dir_all(&dir).is_err() {
        return None;
    }
    let stamp = SystemTime::now().duration_since(UNIX_EPOCH).ok()?.as_secs();
    let path = dir.join(format!("rename-manifest-{stamp}.json"));
    let manifest = RenameManifest {
        folder,
        executed_at: stamp,
        renamed,
        pairs: &plan.pairs,
        failures,
    };
    let json = serde_json::to_string_pretty(&manifest).ok()?;
    fs::write(&path, json).ok()?;
    Some(path.to_string_lossy().to_string())
}

/// 按计划重命名目录下的文件。
#[tauri::command]
pub fn rename_files(
    app: AppHandle,
    folder: String,
    plan: RenamePlan,
) -> Result<RenameReport, String> {
    let dir = Path::new(&folder);
    if !dir.is_dir() {
        return Err(format!("目录不存在或不可读：{folder}"));
    }
    if plan.pairs.is_empty() {
        return Err("没有需要重命名的文件".to_string());
    }

    let sources: HashSet<String> = plan.pairs.iter().map(|pair| pair.from.clone()).collect();
    let mut failures: Vec<RenameFailure> = Vec::new();
    // (临时路径, 目标路径, 原名, 新名)
    let mut staged: Vec<(PathBuf, PathBuf, String, String)> = Vec::new();
    let mut reserved_targets: HashSet<String> = HashSet::new();

    for (index, pair) in plan.pairs.iter().enumerate() {
        let from = match safe_name(&pair.from) {
            Ok(value) => value,
            Err(reason) => {
                failures.push(RenameFailure {
                    from: pair.from.clone(),
                    to: pair.to.clone(),
                    reason,
                });
                continue;
            }
        };
        let to = match safe_name(&pair.to) {
            Ok(value) => value,
            Err(reason) => {
                failures.push(RenameFailure {
                    from: pair.from.clone(),
                    to: pair.to.clone(),
                    reason,
                });
                continue;
            }
        };
        if from == to {
            continue;
        }

        let source = dir.join(from);
        if !source.is_file() {
            failures.push(RenameFailure {
                from: from.to_string(),
                to: to.to_string(),
                reason: "源文件不存在".to_string(),
            });
            continue;
        }

        let target = dir.join(to);
        let target_is_plan_source = sources.contains(to);
        if target.exists() && !target_is_plan_source {
            failures.push(RenameFailure {
                from: from.to_string(),
                to: to.to_string(),
                reason: "目标文件已存在".to_string(),
            });
            continue;
        }
        if !reserved_targets.insert(to.to_lowercase()) {
            failures.push(RenameFailure {
                from: from.to_string(),
                to: to.to_string(),
                reason: "多个文件指向同一个目标名".to_string(),
            });
            continue;
        }

        let temp = dir.join(format!(".formatname-{}-{index}.tmp", std::process::id()));
        match fs::rename(&source, &temp) {
            Ok(_) => staged.push((temp, target, from.to_string(), to.to_string())),
            Err(err) => failures.push(RenameFailure {
                from: from.to_string(),
                to: to.to_string(),
                reason: format!("准备重命名失败：{err}"),
            }),
        }
    }

    let mut renamed: u32 = 0;
    for (temp, target, from, to) in staged {
        match fs::rename(&temp, &target) {
            Ok(_) => renamed += 1,
            Err(err) => {
                // 第二阶段失败时把文件退回原名，避免卡在临时名上。
                let _ = fs::rename(&temp, dir.join(&from));
                failures.push(RenameFailure {
                    from,
                    to,
                    reason: format!("重命名失败：{err}"),
                });
            }
        }
    }

    let manifest_path = write_manifest(&app, &folder, renamed, &plan, &failures);
    Ok(RenameReport {
        renamed,
        failures,
        manifest_path,
    })
}
