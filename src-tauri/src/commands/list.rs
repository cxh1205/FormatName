//! 第 4 步：文件来源。
//!
//! - `list_folder`：真实目录遍历（`formatname_platform::listing`），支持递归与 glob 过滤；
//! - `parse_file_list`：粘贴的文件名清单（`formatname_core::file_list`）。

use std::path::PathBuf;

use formatname_core::file_list::parse_file_list as core_parse_file_list;
use formatname_core::types::FileEntry;
use formatname_platform::listing::{ListOptions, SortOrder, list_folder as platform_list_folder};

use super::CommandError;

/// 列目录的选项。
#[derive(Debug, Clone, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ListFolderRequest {
    pub folder: String,
    #[serde(default)]
    pub recursive: bool,
    #[serde(default)]
    pub include: Vec<String>,
    #[serde(default)]
    pub exclude: Vec<String>,
    #[serde(default)]
    pub sort: Option<String>,
}

/// 排序方式。
fn parse_sort(value: Option<&str>) -> Result<SortOrder, CommandError> {
    match value {
        None | Some("natural") => Ok(SortOrder::Natural),
        Some("name") => Ok(SortOrder::Name),
        Some("mtime") => Ok(SortOrder::Mtime),
        Some("size") => Ok(SortOrder::Size),
        Some(other) => Err(CommandError::new(
            "INVALID_INPUT",
            format!("不支持的排序方式：{other}"),
        )),
    }
}

/// 列目录。
#[tauri::command]
pub fn list_folder(request: ListFolderRequest) -> Result<Vec<FileEntry>, CommandError> {
    let options = ListOptions {
        recursive: request.recursive,
        include: request.include,
        exclude: request.exclude,
        sort: parse_sort(request.sort.as_deref())?,
    };
    platform_list_folder(&PathBuf::from(request.folder), &options).map_err(super::platform_error)
}

/// 解析粘贴的文件名清单。
#[tauri::command]
pub fn parse_file_list(text: String) -> Result<Vec<String>, CommandError> {
    Ok(core_parse_file_list(&text))
}
