//! 第 6 步：执行重命名与撤销。
//!
//! 真正的改名在 `formatname_platform::rename`（两阶段 + manifest）；
//! 这里只做参数转换。

use std::path::PathBuf;

use formatname_core::types::RenamePair;
use formatname_platform::data_dir::data_dir;
use formatname_platform::rename::{
    rename_files as platform_rename_files, undo_rename as platform_undo_rename,
};

use super::CommandError;

/// 重命名报告。
#[derive(Debug, Clone, serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RenameReport {
    pub renamed: usize,
    pub failures: Vec<formatname_core::types::RenameFailure>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub manifest_path: Option<String>,
}

/// 执行重命名。
#[tauri::command]
pub fn rename_files(folder: String, pairs: Vec<RenamePair>) -> Result<RenameReport, CommandError> {
    let outcome = platform_rename_files(&data_dir().path, &PathBuf::from(folder), &pairs)
        .map_err(super::platform_error)?;
    Ok(RenameReport {
        renamed: outcome.renamed,
        failures: outcome.failures,
        manifest_path: outcome
            .manifest_path
            .map(|path| path.to_string_lossy().into_owned()),
    })
}

/// 撤销上一次重命名。
#[tauri::command]
pub fn undo_rename(
    folder: String,
    manifest_path: Option<String>,
) -> Result<RenameReport, CommandError> {
    let manifest = manifest_path.map(PathBuf::from);
    let outcome = platform_undo_rename(
        &data_dir().path,
        &PathBuf::from(folder),
        manifest.as_deref(),
    )
    .map_err(super::platform_error)?;
    Ok(RenameReport {
        renamed: outcome.renamed,
        failures: outcome.failures,
        manifest_path: outcome
            .manifest_path
            .map(|path| path.to_string_lossy().into_owned()),
    })
}
