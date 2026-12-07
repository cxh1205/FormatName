//! 列目录（第 4 步的「作业文件夹」来源）。
//!
//! 规则（AGENTS.md §1 / §7；手册 §3.6 / §7）：
//! - 只返回**文件名**与**大小**，绝不读文件内容；
//! - 只列文件，不列目录；跳过以 `.` 开头的隐藏项（文件与目录都跳）；
//! - `include` / `exclude` 用 globset 过滤，`exclude` 优先于 `include`；
//! - `recursive` 用 walkdir 递归子目录；
//! - 排序：`natural`（自然序）/ `name` / `mtime` / `size`。
//!
//! 领域规则不在这里实现：自然序比较复用 `formatname_core::natural_sort`，
//! 本模块只负责「怎么取、怎么排」。

use std::fs;
use std::path::Path;
use std::time::SystemTime;

use formatname_core::natural_sort::natural_sort_by;
use formatname_core::types::FileEntry;
use globset::{Glob, GlobSet, GlobSetBuilder};
use walkdir::WalkDir;

pub use crate::error::PlatformError;

/// 列目录的排序方式。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum SortOrder {
    /// 自然序（`file2` 在 `file10` 前）。
    #[default]
    Natural,
    /// 按文件名（大小写折叠后比较）。
    Name,
    /// 按修改时间（**最近修改的在前**）。
    Mtime,
    /// 按大小（**最大的在前**）。
    Size,
}

impl SortOrder {
    /// 解析排序方式；非法值报错。
    ///
    /// 接受 `natural` / `name` / `mtime` / `size`（忽略大小写与首尾空白）。
    pub fn parse(value: &str) -> Result<Self, PlatformError> {
        match value.trim().to_ascii_lowercase().as_str() {
            "natural" => Ok(SortOrder::Natural),
            "name" => Ok(SortOrder::Name),
            "mtime" => Ok(SortOrder::Mtime),
            "size" => Ok(SortOrder::Size),
            other => Err(PlatformError::InvalidInput(format!(
                "未知的排序方式：{other}（可用 natural / name / mtime / size）"
            ))),
        }
    }

    /// 稳定的短标识，写进 JSON 输出。
    pub fn as_str(self) -> &'static str {
        match self {
            SortOrder::Natural => "natural",
            SortOrder::Name => "name",
            SortOrder::Mtime => "mtime",
            SortOrder::Size => "size",
        }
    }
}

impl std::str::FromStr for SortOrder {
    type Err = PlatformError;

    fn from_str(value: &str) -> Result<Self, Self::Err> {
        SortOrder::parse(value)
    }
}

/// 列目录的选项。
#[derive(Debug, Clone, Default)]
pub struct ListOptions {
    /// 是否递归子目录。
    pub recursive: bool,
    /// 包含的 glob（可重复）；为空表示不过滤。
    pub include: Vec<String>,
    /// 排除的 glob（可重复）；优先于 `include`。
    pub exclude: Vec<String>,
    /// 排序方式。
    pub sort: SortOrder,
}

/// 列目录时收集到的原始信息（排序用）。
#[derive(Debug, Clone)]
struct ListedFile {
    /// 文件名（不含目录）。
    name: String,
    /// 相对目录的路径（用 `/` 连接），用于 glob 匹配。
    relative: String,
    /// 字节数。
    size: Option<u64>,
    /// 修改时间。
    modified: Option<SystemTime>,
}

/// 编译一组 glob；空列表返回 `None`（表示不过滤）。
fn compile_globs(patterns: &[String]) -> Result<Option<GlobSet>, PlatformError> {
    if patterns.is_empty() {
        return Ok(None);
    }
    let mut builder = GlobSetBuilder::new();
    for pattern in patterns {
        let trimmed = pattern.trim();
        if trimmed.is_empty() {
            continue;
        }
        let glob = Glob::new(trimmed).map_err(|error| {
            PlatformError::InvalidInput(format!("非法的 glob：{trimmed}（{error}）"))
        })?;
        builder.add(glob);
    }
    let set = builder
        .build()
        .map_err(|error| PlatformError::InvalidInput(format!("glob 集合无法编译：{error}")))?;
    Ok(Some(set))
}

/// 名字是否匹配 glob 集合（同时试文件名与相对路径）。
fn matches(set: Option<&GlobSet>, name: &str, relative: &str) -> bool {
    let Some(set) = set else {
        return false;
    };
    set.is_match(name) || set.is_match(relative)
}

/// 是否是隐藏项（以 `.` 开头）。
fn is_hidden(name: &str) -> bool {
    name.starts_with('.')
}

/// 相对路径（统一用 `/` 连接）。
fn relative_path(folder: &Path, path: &Path) -> String {
    let Ok(relative) = path.strip_prefix(folder) else {
        return path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default();
    };
    relative
        .components()
        .map(|component| component.as_os_str().to_string_lossy().into_owned())
        .collect::<Vec<String>>()
        .join("/")
}

/// 非递归：只取目录下的文件。
fn collect_shallow(folder: &Path) -> Result<Vec<ListedFile>, PlatformError> {
    let reader = fs::read_dir(folder).map_err(|error| match error.kind() {
        std::io::ErrorKind::PermissionDenied => PlatformError::PermissionDenied(format!(
            "无法读取目录：{}（{error}）",
            folder.display()
        )),
        _ => PlatformError::Io(format!("无法读取目录：{}（{error}）", folder.display())),
    })?;

    let mut files = Vec::new();
    for entry in reader {
        let Ok(entry) = entry else {
            continue;
        };
        // 与递归模式一致：只看普通文件，不跟随符号链接。
        if !entry
            .file_type()
            .map(|kind| kind.is_file())
            .unwrap_or(false)
        {
            continue;
        }
        let name = entry.file_name().to_string_lossy().into_owned();
        if is_hidden(&name) {
            continue;
        }
        let metadata = entry.metadata().ok();
        files.push(ListedFile {
            relative: name.clone(),
            size: metadata.as_ref().map(|meta| meta.len()),
            modified: metadata.as_ref().and_then(|meta| meta.modified().ok()),
            name,
        });
    }
    Ok(files)
}

/// 递归：用 walkdir 走遍子目录（隐藏目录整棵跳过）。
fn collect_deep(folder: &Path) -> Result<Vec<ListedFile>, PlatformError> {
    let walker = WalkDir::new(folder)
        .min_depth(1)
        .follow_links(false)
        .into_iter()
        .filter_entry(|entry| {
            let name = entry.file_name().to_string_lossy();
            !is_hidden(&name)
        });

    let mut files = Vec::new();
    for entry in walker {
        let Ok(entry) = entry else {
            continue;
        };
        if !entry.file_type().is_file() {
            continue;
        }
        let path = entry.path();
        let Some(name) = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
        else {
            continue;
        };
        let metadata = entry.metadata().ok();
        files.push(ListedFile {
            relative: relative_path(folder, path),
            size: metadata.as_ref().map(|meta| meta.len()),
            modified: metadata.as_ref().and_then(|meta| meta.modified().ok()),
            name,
        });
    }
    Ok(files)
}

/// 修改时间排序键：未知时间排最后。
fn mtime_key(entry: &ListedFile) -> (u8, SystemTime) {
    match entry.modified {
        Some(time) => (1, time),
        None => (0, SystemTime::UNIX_EPOCH),
    }
}

/// 大小排序键：拿不到大小排最后。
fn size_key(entry: &ListedFile) -> (u8, u64) {
    match entry.size {
        Some(size) => (1, size),
        None => (0, 0),
    }
}

/// 按指定方式排序。
fn sort_files(files: Vec<ListedFile>, sort: SortOrder) -> Vec<ListedFile> {
    match sort {
        SortOrder::Natural => natural_sort_by(&files, |entry| entry.name.clone()),
        SortOrder::Name => {
            let mut sorted = files;
            sorted.sort_by(|left, right| {
                left.name
                    .to_lowercase()
                    .cmp(&right.name.to_lowercase())
                    .then_with(|| left.name.cmp(&right.name))
            });
            sorted
        }
        // 最近修改的在前。
        SortOrder::Mtime => {
            let mut sorted = files;
            sorted.sort_by_key(|entry| std::cmp::Reverse(mtime_key(entry)));
            sorted
        }
        // 最大的在前。
        SortOrder::Size => {
            let mut sorted = files;
            sorted.sort_by_key(|entry| std::cmp::Reverse(size_key(entry)));
            sorted
        }
    }
}

/// 列出目录下的文件。
///
/// - 只列文件（目录本身不出现），跳过 `.` 开头的隐藏项；
/// - `include` 非空时，文件必须命中其中至少一个 glob；
/// - `exclude` 命中即排除（优先于 `include`）；
/// - 递归模式返回的是**文件名**（不含子目录），跨层同名文件都会列出。
pub fn list_folder(folder: &Path, options: &ListOptions) -> Result<Vec<FileEntry>, PlatformError> {
    if !folder.is_dir() {
        return Err(PlatformError::NotFound(format!(
            "目录不存在或不可读：{}",
            folder.display()
        )));
    }

    let include = compile_globs(&options.include)?;
    let exclude = compile_globs(&options.exclude)?;

    let files = if options.recursive {
        collect_deep(folder)?
    } else {
        collect_shallow(folder)?
    };

    let kept: Vec<ListedFile> = files
        .into_iter()
        .filter(|entry| {
            if matches(exclude.as_ref(), &entry.name, &entry.relative) {
                return false;
            }
            match include.as_ref() {
                Some(set) => matches(Some(set), &entry.name, &entry.relative),
                None => true,
            }
        })
        .collect();

    Ok(sort_files(kept, options.sort)
        .into_iter()
        .map(|entry| FileEntry {
            name: entry.name,
            size: entry.size,
        })
        .collect())
}
