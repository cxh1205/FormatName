//! 列目录。桌面的第 4 步用，Web 端不走这里（浏览器不允许网页列目录）。

use std::fs;
use std::path::Path;

use serde::Serialize;

/// 返回给前端的文件项。字段名保持 camelCase，与 TypeScript 的 FileEntry 对齐。
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FileEntry {
    pub name: String,
    pub size: Option<u64>,
}

/// 列出目录下的文件（不递归，跳过子目录与隐藏文件）。
#[tauri::command]
pub fn list_files(folder: String) -> Result<Vec<FileEntry>, String> {
    let dir = Path::new(&folder);
    if !dir.is_dir() {
        return Err(format!("目录不存在或不可读：{folder}"));
    }

    let read_dir = fs::read_dir(dir).map_err(|err| format!("读取目录失败：{err}"))?;
    let mut files: Vec<FileEntry> = Vec::new();

    for entry in read_dir {
        let entry = match entry {
            Ok(value) => value,
            Err(err) => {
                log::warn!("跳过无法读取的目录项：{err}");
                continue;
            }
        };
        let path = entry.path();
        if !path.is_file() {
            continue;
        }
        let Some(name) = path.file_name().and_then(|name| name.to_str()) else {
            continue;
        };
        if name.starts_with('.') {
            continue;
        }
        files.push(FileEntry {
            name: name.to_string(),
            size: entry.metadata().ok().map(|meta| meta.len()),
        });
    }

    files.sort_by(|a, b| a.name.to_lowercase().cmp(&b.name.to_lowercase()));
    Ok(files)
}
