//! 状态文件的读写与持久化路径解析。
//!
//! 规则（AGENTS.md 5.2）：
//! 1. `FORMATNAME_DATA_DIR` 环境变量优先（测试/企业部署用）；
//! 2. 桌面端（安装版与免安装版一致）默认写到**可执行文件同目录的 `data/`**，
//!    这样用户删除程序目录即可一次清干净；
//! 3. 程序目录不可写（例如 Program Files、只读介质）时回退到系统标准路径，
//!    保证应用仍可启动。
//!
//! AppImage 的可执行文件位于只读挂载点，因此优先使用 `.AppImage` 文件所在目录。

use std::fs;
use std::path::{Path, PathBuf};

use serde_json::Value;
use tauri::{AppHandle, Manager};

/// 状态文件名。
const STATE_FILE: &str = "workflow.json";
/// 数据子目录名，固定放在程序旁边。
const DATA_SUBDIR: &str = "data";

/// 环境变量覆盖，测试与特殊部署时用。
fn env_data_dir() -> Option<PathBuf> {
    std::env::var_os("FORMATNAME_DATA_DIR")
        .filter(|value| !value.is_empty())
        .map(PathBuf::from)
}

/// 可执行文件所在目录。
fn exe_dir() -> Option<PathBuf> {
    std::env::current_exe()
        .ok()
        .and_then(|path| path.parent().map(Path::to_path_buf))
}

/// AppImage 的挂载点不可写，改用 `.AppImage` 文件所在目录。
fn appimage_dir() -> Option<PathBuf> {
    std::env::var_os("APPIMAGE")
        .map(PathBuf::from)
        .and_then(|path| path.parent().map(Path::to_path_buf))
}

/// 程序同目录的 `data/`。
fn program_data_dirs() -> Vec<PathBuf> {
    let mut dirs = Vec::new();
    if let Some(base) = appimage_dir() {
        dirs.push(base.join(DATA_SUBDIR));
    }
    if let Some(base) = exe_dir() {
        dirs.push(base.join(DATA_SUBDIR));
    }
    dirs
}

/// 可写性探测：建目录并尝试写入再删除一个临时文件。
fn probe_writable(dir: &Path) -> bool {
    if fs::create_dir_all(dir).is_err() {
        return false;
    }
    let probe = dir.join(format!(".formatname-probe-{}", std::process::id()));
    match fs::write(&probe, b"probe") {
        Ok(_) => {
            let _ = fs::remove_file(&probe);
            true
        }
        Err(_) => false,
    }
}

/// 系统标准路径；取不到时退化到临时目录，保证应用仍能启动。
fn system_data_dir(app: &AppHandle) -> PathBuf {
    match app.path().app_data_dir() {
        Ok(dir) => dir,
        Err(err) => {
            log::warn!("无法解析系统应用数据目录（{err}），退回临时目录");
            std::env::temp_dir().join("com.formatname.app")
        }
    }
}

/// 按优先级解析最终的数据目录。
pub fn resolve_data_dir(app: &AppHandle) -> PathBuf {
    if let Some(dir) = env_data_dir() {
        if probe_writable(&dir) {
            return dir;
        }
        log::warn!("FORMATNAME_DATA_DIR 指向的目录不可写：{}", dir.display());
    }

    for dir in program_data_dirs() {
        if probe_writable(&dir) {
            log::info!("数据目录：{}（随程序目录一同删除）", dir.display());
            return dir;
        }
        log::warn!("程序目录不可写，尝试下一个位置：{}", dir.display());
    }

    let dir = system_data_dir(app);
    if !probe_writable(&dir) {
        log::warn!("系统标准路径不可写：{}", dir.display());
    }
    dir
}

/// 状态文件的完整路径。
pub fn state_path(app: &AppHandle) -> PathBuf {
    resolve_data_dir(app).join(STATE_FILE)
}

/// 读取状态。文件不存在、为空或损坏时返回 None，不阻断启动。
#[tauri::command]
pub fn load_state(app: AppHandle) -> Result<Option<Value>, String> {
    let path = state_path(&app);
    if !path.exists() {
        return Ok(None);
    }
    let raw = fs::read_to_string(&path).map_err(|err| format!("读取状态文件失败：{err}"))?;
    if raw.trim().is_empty() {
        return Ok(None);
    }
    match serde_json::from_str::<Value>(&raw) {
        Ok(value) => Ok(Some(value)),
        Err(err) => {
            log::warn!("状态文件损坏，已忽略：{err}");
            Ok(None)
        }
    }
}

/// 保存状态。先写临时文件再替换，避免中途崩溃留下半个 JSON。
#[tauri::command]
pub fn save_state(app: AppHandle, state: Value) -> Result<(), String> {
    let dir = resolve_data_dir(&app);
    fs::create_dir_all(&dir).map_err(|err| format!("创建状态目录失败：{err}"))?;

    let path = dir.join(STATE_FILE);
    let json =
        serde_json::to_string_pretty(&state).map_err(|err| format!("序列化状态失败：{err}"))?;

    let tmp = path.with_extension("json.tmp");
    fs::write(&tmp, json).map_err(|err| format!("写入临时状态文件失败：{err}"))?;
    // Windows 下 rename 不能覆盖已存在的文件，先删旧文件。
    if path.exists() {
        let _ = fs::remove_file(&path);
    }
    fs::rename(&tmp, &path).map_err(|err| format!("替换状态文件失败：{err}"))?;
    Ok(())
}

/// 清空状态文件。
#[tauri::command]
pub fn clear_state(app: AppHandle) -> Result<(), String> {
    let path = state_path(&app);
    if path.exists() {
        fs::remove_file(&path).map_err(|err| format!("删除状态文件失败：{err}"))?;
    }
    Ok(())
}
