//! 重命名（两阶段）与撤销。
//!
//! 安全约定（AGENTS.md §1.7；手册 §7）：
//! - **两阶段**：先把源文件改成临时名（`.<原名>.fmn-tmp-<n>`），再改成目标名，
//!   这样 `a → b`、`b → a` 这种互换不会互相覆盖；
//! - **拒绝路径穿越**：源名与目标名都必须是单段文件名（不含 `/` `\`、不是 `.` / `..`）；
//! - **不覆盖**：目标已存在就记一条失败，绝不覆盖；
//! - **不删用户文件**：失败只记录，不 panic；
//! - 每次执行都往**数据目录**写一份 `rename-manifest-<epoch秒>.json`，
//!   撤销按 manifest 反向改名。
//!
//! 领域规则（目标名怎么算、冲突怎么处理）来自 `formatname_core::rename_plan`，
//! 本模块只负责「怎么落盘」。

use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};

use formatname_core::types::{RenameFailure, RenameFailureCode, RenamePair};
use serde::{Deserialize, Serialize};

use crate::error::PlatformError;

/// manifest 的文件名前缀。
pub const MANIFEST_PREFIX: &str = "rename-manifest-";

/// manifest 的扩展名。
pub const MANIFEST_SUFFIX: &str = ".json";

/// 一次重命名（或撤销）的结果。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RenameOutcome {
    /// 成功改名的条数。
    pub renamed: usize,
    /// 失败条目（不删除任何用户文件）。
    pub failures: Vec<RenameFailure>,
    /// 本次写下的 manifest 路径；撤销时是「被依据的」那份 manifest。
    pub manifest_path: Option<PathBuf>,
}

/// manifest 的内容：出问题时可据此人工回滚。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenameManifest {
    /// 被改名的目录。
    pub folder: String,
    /// 执行时间（epoch 秒）。
    pub executed_at: u64,
    /// 执行时间（ISO 8601）。
    pub executed_at_iso: String,
    /// 成功改名的条数。
    pub renamed: usize,
    /// 本次的全部计划（`from` → `to`）。
    pub pairs: Vec<RenamePair>,
    /// 真正改成功的条目；`None` 表示旧版 manifest（退回用 `pairs`）。
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub applied: Option<Vec<RenamePair>>,
    /// 失败条目。
    #[serde(default)]
    pub failures: Vec<RenameFailure>,
}

/// 一条失败记录。
fn failure(from: &str, to: &str, code: RenameFailureCode) -> RenameFailure {
    RenameFailure {
        from: from.to_string(),
        to: to.to_string(),
        code,
    }
}

/// IO 错误映射到失败码。
fn io_failure_code(error: &std::io::Error) -> RenameFailureCode {
    match error.kind() {
        std::io::ErrorKind::PermissionDenied => RenameFailureCode::PermissionDenied,
        std::io::ErrorKind::NotFound => RenameFailureCode::SourceNotFound,
        _ => RenameFailureCode::IoError,
    }
}

/// 校验文件名：必须是**单段**文件名，拒绝路径穿越。
fn safe_name(name: &str) -> Result<&str, PlatformError> {
    let trimmed = name.trim();
    if trimmed.is_empty() {
        return Err(PlatformError::InvalidInput("文件名不能为空".to_string()));
    }
    if trimmed.contains('/') || trimmed.contains('\\') {
        return Err(PlatformError::InvalidInput(
            "文件名不能包含路径分隔符".to_string(),
        ));
    }
    if trimmed == "." || trimmed == ".." {
        return Err(PlatformError::InvalidInput(
            "文件名不能是 . 或 ..".to_string(),
        ));
    }
    if trimmed.contains('\0') {
        return Err(PlatformError::InvalidInput(
            "文件名不能包含空字符".to_string(),
        ));
    }
    #[cfg(target_os = "windows")]
    if let Some(reason) = windows_name_problem(trimmed) {
        return Err(PlatformError::InvalidInput(reason));
    }
    Ok(trimmed)
}

/// Windows 上这些名字根本无法创建，提前拒绝比等 IO 报错更清楚。
#[cfg(target_os = "windows")]
fn windows_name_problem(name: &str) -> Option<String> {
    if name
        .chars()
        .any(|ch| matches!(ch, ':' | '*' | '?' | '"' | '<' | '>' | '|'))
    {
        return Some("文件名不能包含 : * ? \" < > |".to_string());
    }
    let stem = name.split('.').next().unwrap_or(name);
    let reserved = matches!(
        stem.to_ascii_uppercase().as_str(),
        "CON"
            | "PRN"
            | "AUX"
            | "NUL"
            | "COM1"
            | "COM2"
            | "COM3"
            | "COM4"
            | "COM5"
            | "COM6"
            | "COM7"
            | "COM8"
            | "COM9"
            | "LPT1"
            | "LPT2"
            | "LPT3"
            | "LPT4"
            | "LPT5"
            | "LPT6"
            | "LPT7"
            | "LPT8"
            | "LPT9"
    );
    if reserved {
        return Some("文件名是 Windows 保留设备名".to_string());
    }
    None
}

/// 目录必须存在。
fn ensure_folder(folder: &Path) -> Result<(), PlatformError> {
    if !folder.is_dir() {
        return Err(PlatformError::NotFound(format!(
            "目录不存在或不可读：{}",
            folder.display()
        )));
    }
    Ok(())
}

/// 当前时间（epoch 秒）。
fn epoch_seconds() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|value| value.as_secs())
        .unwrap_or(0)
}

/// 当前时间（ISO 8601，秒精度）。
fn iso_now() -> String {
    chrono::Utc::now().format("%Y-%m-%dT%H:%M:%SZ").to_string()
}

/// 临时名用的短名（避免临时名超过文件系统长度上限）。
fn short_stem(name: &str, limit: usize) -> String {
    if name.len() <= limit {
        return name.to_string();
    }
    let mut out = String::new();
    let mut size = 0usize;
    for ch in name.chars() {
        let width = ch.len_utf8();
        if size + width > limit {
            break;
        }
        out.push(ch);
        size += width;
    }
    out
}

/// 找一个空闲的临时名：`.<原名>.fmn-tmp-<n>`。
fn reserve_temp_path(folder: &Path, from: &str, index: usize) -> Option<PathBuf> {
    let stem = short_stem(from, 120);
    let base = folder.join(format!(".{stem}.fmn-tmp-{index}"));
    if !base.exists() {
        return Some(base);
    }
    for attempt in 1..1000u32 {
        let candidate = folder.join(format!(".{stem}.fmn-tmp-{index}-{attempt}"));
        if !candidate.exists() {
            return Some(candidate);
        }
    }
    None
}

/// 阶段一之后的中间状态。
struct Staged {
    /// 临时名（阶段一之后文件所在的位置）。
    temp: PathBuf,
    /// 目标路径（阶段二）。
    target: PathBuf,
    /// 原名（回滚用）。
    from: String,
    /// 目标名。
    to: String,
}

/// 阶段二失败时把文件退回原名（尽力而为，不删文件）。
fn restore(item: &Staged, folder: &Path) {
    let original = folder.join(&item.from);
    if original.exists() {
        return;
    }
    let _ = fs::rename(&item.temp, &original);
}

/// 执行一批改名（两阶段）。
///
/// `jobs` 是 `(原名, 目标名)` 列表。返回 `(成功条数, 失败列表, 成功明细)`。
fn execute_jobs(
    folder: &Path,
    jobs: &[(String, String)],
) -> (usize, Vec<RenameFailure>, Vec<RenamePair>) {
    let mut failures: Vec<RenameFailure> = Vec::new();
    let mut staged: Vec<Staged> = Vec::new();
    let mut sources: HashSet<String> = HashSet::new();
    let mut targets: HashSet<String> = HashSet::new();

    // 阶段一：全部改成临时名。
    for (index, (from_raw, to_raw)) in jobs.iter().enumerate() {
        let from = match safe_name(from_raw) {
            Ok(value) => value.to_string(),
            Err(_) => {
                failures.push(failure(from_raw, to_raw, RenameFailureCode::InvalidName));
                continue;
            }
        };
        let to = match safe_name(to_raw) {
            Ok(value) => value.to_string(),
            Err(_) => {
                failures.push(failure(from_raw, to_raw, RenameFailureCode::InvalidName));
                continue;
            }
        };
        if from == to {
            continue;
        }
        if !sources.insert(from.clone()) {
            // 同一个源文件出现两次：第一次已经把它改成临时名了。
            failures.push(failure(&from, &to, RenameFailureCode::SourceNotFound));
            continue;
        }
        if !targets.insert(to.to_lowercase()) {
            // 同一批里两个文件指向同一个目标名。
            failures.push(failure(&from, &to, RenameFailureCode::TargetExists));
            continue;
        }
        let source = folder.join(&from);
        if !source.is_file() {
            failures.push(failure(&from, &to, RenameFailureCode::SourceNotFound));
            continue;
        }
        let Some(temp) = reserve_temp_path(folder, &from, index) else {
            failures.push(failure(&from, &to, RenameFailureCode::IoError));
            continue;
        };
        match fs::rename(&source, &temp) {
            Ok(()) => staged.push(Staged {
                temp,
                target: folder.join(&to),
                from,
                to,
            }),
            Err(error) => failures.push(failure(&from, &to, io_failure_code(&error))),
        }
    }

    // 阶段二：临时名改成目标名。
    let mut renamed = 0usize;
    let mut applied: Vec<RenamePair> = Vec::new();
    for item in staged {
        if item.target.exists() {
            // 目标已存在：拒绝，不覆盖。
            restore(&item, folder);
            failures.push(failure(
                &item.from,
                &item.to,
                RenameFailureCode::TargetExists,
            ));
            continue;
        }
        match fs::rename(&item.temp, &item.target) {
            Ok(()) => {
                renamed += 1;
                applied.push(RenamePair {
                    from: item.from.clone(),
                    to: item.to.clone(),
                });
            }
            Err(error) => {
                restore(&item, folder);
                failures.push(failure(&item.from, &item.to, io_failure_code(&error)));
            }
        }
    }

    (renamed, failures, applied)
}

/// 按计划重命名目录下的文件。
///
/// - 两阶段执行（临时名 → 目标名），互换不会互相覆盖；
/// - 目标已存在 → 记一条 `TARGET_EXISTS`，**不覆盖**；
/// - 源不存在 → 记一条 `SOURCE_NOT_FOUND`；
/// - 名字非法（含路径分隔符、`.` / `..`）→ 记一条 `INVALID_NAME`；
/// - 成功后往数据目录写一份 `rename-manifest-<epoch秒>.json`。
pub fn rename_files(
    data_dir: &Path,
    folder: &Path,
    pairs: &[RenamePair],
) -> Result<RenameOutcome, PlatformError> {
    ensure_folder(folder)?;
    if pairs.is_empty() {
        return Ok(RenameOutcome {
            renamed: 0,
            failures: Vec::new(),
            manifest_path: None,
        });
    }

    let jobs: Vec<(String, String)> = pairs
        .iter()
        .map(|pair| (pair.from.clone(), pair.to.clone()))
        .collect();
    let (renamed, failures, applied) = execute_jobs(folder, &jobs);

    let manifest = RenameManifest {
        folder: folder.to_string_lossy().into_owned(),
        executed_at: epoch_seconds(),
        executed_at_iso: iso_now(),
        renamed,
        pairs: pairs.to_vec(),
        applied: Some(applied),
        failures: failures.clone(),
    };
    let manifest_path = write_manifest(data_dir, &manifest);

    Ok(RenameOutcome {
        renamed,
        failures,
        manifest_path,
    })
}

/// 撤销一次重命名：读 manifest，按 `from → to` 反向改名。
///
/// - `manifest_path` 为 `None` 时用数据目录里最新的一份 manifest；
/// - 目标（原名）已存在 → 拒绝并报告，**不覆盖**；
/// - 撤销**不再写**新的 manifest（否则「最新 manifest」会指向撤销记录）。
pub fn undo_rename(
    data_dir: &Path,
    folder: &Path,
    manifest_path: Option<&Path>,
) -> Result<RenameOutcome, PlatformError> {
    ensure_folder(folder)?;
    let path = match manifest_path {
        Some(path) => path.to_path_buf(),
        None => latest_manifest(data_dir).ok_or_else(|| {
            PlatformError::NotFound("数据目录里没有可用的 rename-manifest".to_string())
        })?,
    };
    let manifest = read_manifest(&path)?;

    let pairs = manifest
        .applied
        .clone()
        .unwrap_or_else(|| manifest.pairs.clone());
    // 反向改名，并按倒序处理（先还原后改的，避免互相占用）。
    let jobs: Vec<(String, String)> = pairs
        .iter()
        .rev()
        .map(|pair| (pair.to.clone(), pair.from.clone()))
        .collect();
    let (renamed, failures, _) = execute_jobs(folder, &jobs);

    Ok(RenameOutcome {
        renamed,
        failures,
        manifest_path: Some(path),
    })
}

/// manifest 在目录里的文件名。
fn manifest_file_name(stamp: u64) -> String {
    format!("{MANIFEST_PREFIX}{stamp}{MANIFEST_SUFFIX}")
}

/// 写 manifest 到数据目录；写不进去时返回 `None`（改名本身已经完成）。
fn write_manifest(data_dir: &Path, manifest: &RenameManifest) -> Option<PathBuf> {
    let dir = data_dir.to_path_buf();
    if fs::create_dir_all(&dir).is_err() {
        return None;
    }
    // 同一秒内多次执行时，文件名顺延，避免互相覆盖。
    let mut stamp = manifest.executed_at;
    let mut path = dir.join(manifest_file_name(stamp));
    while path.exists() {
        stamp += 1;
        path = dir.join(manifest_file_name(stamp));
    }
    let text = serde_json::to_string_pretty(manifest).ok()?;
    fs::write(&path, text).ok()?;
    Some(path)
}

/// 数据目录里最新的一份 manifest。
pub fn latest_manifest(dir: &Path) -> Option<PathBuf> {
    let reader = fs::read_dir(dir).ok()?;
    let mut best: Option<(u64, PathBuf)> = None;
    for entry in reader.flatten() {
        let path = entry.path();
        let Some(name) = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
        else {
            continue;
        };
        let Some(stamp) = name
            .strip_prefix(MANIFEST_PREFIX)
            .and_then(|rest| rest.strip_suffix(MANIFEST_SUFFIX))
            .and_then(|rest| rest.parse::<u64>().ok())
        else {
            continue;
        };
        if best.as_ref().map(|(best, _)| stamp > *best).unwrap_or(true) {
            best = Some((stamp, path));
        }
    }
    best.map(|(_, path)| path)
}

/// 读 manifest。
pub fn read_manifest(path: &Path) -> Result<RenameManifest, PlatformError> {
    let text = fs::read_to_string(path).map_err(|error| match error.kind() {
        std::io::ErrorKind::NotFound => {
            PlatformError::NotFound(format!("manifest 不存在：{}", path.display()))
        }
        _ => PlatformError::Io(format!("无法读取 manifest：{}（{error}）", path.display())),
    })?;
    serde_json::from_str(&text).map_err(|error| {
        PlatformError::InvalidInput(format!(
            "manifest 内容无法解析：{}（{error}）",
            path.display()
        ))
    })
}
