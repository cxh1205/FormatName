//! 数据目录解析（规则见 AGENTS.md §5.1、spec 与手册 §3.6）。
//!
//! 优先级：
//! 1. 环境变量 `FORMATNAME_DATA_DIR`（兼容别名 `FNM_DATA_DIR`）；
//! 2. CLI 探测到已安装的桌面版 → 复用它的数据目录；
//! 3. AppImage：`.AppImage` 文件所在目录的 `data/`；
//! 4. 可执行文件同目录的 `data/`（Windows 便携版、Linux tar.gz 便携版）；
//! 5. macOS：可执行文件位于 `*.app/Contents/MacOS/` 时，取**该 `.app` 所在目录**的 `data/`
//!    （不写进包内；发现旧的包内 `data/workflow.json` 时复制迁移一次并保留旧目录）；
//! 6. 系统标准路径（`com.formatname.app`）；
//! 7. 兜底：临时目录（保证能启动）。

use std::env;
use std::fs;
use std::path::{Path, PathBuf};

/// 目录的来源，用于 `fmn status` 之类的诊断输出。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DataDirSource {
    /// 命令行显式指定（`--data-dir`）。
    Explicit,
    /// 环境变量指定。
    Env,
    /// 复用了已安装桌面版的数据目录。
    App,
    /// AppImage 同目录。
    AppImage,
    /// 可执行文件同目录（便携版）。
    Executable,
    /// macOS 的 `.app` 同级目录。
    MacBundle,
    /// 系统标准路径。
    System,
    /// 临时目录兜底。
    Temp,
}

impl DataDirSource {
    /// 稳定的短标识，写进 JSON 输出。
    pub fn as_str(self) -> &'static str {
        match self {
            DataDirSource::Explicit => "explicit",
            DataDirSource::Env => "env",
            DataDirSource::App => "app",
            DataDirSource::AppImage => "appimage",
            DataDirSource::Executable => "executable",
            DataDirSource::MacBundle => "mac-bundle",
            DataDirSource::System => "system",
            DataDirSource::Temp => "temp",
        }
    }
}

/// 解析数据目录时可注入的条件（测试用；生产用 [`resolve_data_dir`]）。
#[derive(Debug, Clone, Default)]
pub struct DataDirOptions {
    /// 命令行显式指定（`--data-dir`）。
    pub explicit: Option<PathBuf>,
    /// 使用独立状态（`--isolated`），不复用安装版目录。
    pub isolated: bool,
    /// 已安装桌面版的数据目录（由探测得到）。
    pub app_data_dir: Option<PathBuf>,
    /// 当前可执行文件路径。
    pub exe_path: Option<PathBuf>,
    /// 探测到的安装版可执行文件路径（用于 macOS 的 `.app` 判定）。
    pub app_exe_path: Option<PathBuf>,
    /// 环境变量给出的目录。
    pub env_dir: Option<PathBuf>,
    /// 临时目录兜底。
    pub temp_dir: Option<PathBuf>,
}

/// 解析结果：目录路径 + 来源。
#[derive(Debug, Clone)]
pub struct DataDir {
    pub path: PathBuf,
    pub source: DataDirSource,
}

/// 目录是否可写（不存在时看父目录）。
pub fn is_writable(dir: &Path) -> bool {
    if dir.exists() {
        let probe = dir.join(".formatname-write-probe");
        match fs::write(&probe, b"") {
            Ok(()) => {
                let _ = fs::remove_file(&probe);
                true
            }
            Err(_) => false,
        }
    } else {
        match dir.parent() {
            Some(parent) => is_writable(parent),
            None => false,
        }
    }
}

/// 读取环境变量里的目录（`FORMATNAME_DATA_DIR`，兼容别名 `FNM_DATA_DIR`）。
pub fn env_data_dir() -> Option<PathBuf> {
    env::var_os("FORMATNAME_DATA_DIR")
        .or_else(|| env::var_os("FNM_DATA_DIR"))
        .map(PathBuf::from)
        .filter(|path| !path.as_os_str().is_empty())
}

/// 当前可执行文件路径。
pub fn current_exe() -> Option<PathBuf> {
    env::current_exe().ok()
}

/// 系统标准数据目录（`com.formatname.app`）。
fn system_data_dir() -> Option<PathBuf> {
    if cfg!(target_os = "windows") {
        dirs::data_dir().map(|dir| dir.join("com.formatname.app"))
    } else if cfg!(target_os = "macos") {
        dirs::data_dir().map(|dir| dir.join("com.formatname.app"))
    } else {
        dirs::data_dir().map(|dir| dir.join("com.formatname.app"))
    }
}

/// 临时目录兜底。
fn temp_data_dir() -> Option<PathBuf> {
    dirs::data_dir()
        .or_else(dirs::home_dir)
        .map(|dir| dir.join(".formatname"))
        .or_else(|| env::temp_dir().map(|dir| dir.join("formatname")))
}

/// macOS 的 `.app` 包：可执行文件在 `Foo.app/Contents/MacOS/` 里时，
/// 数据目录取 `Foo.app` **所在目录**的 `data/`，不写进包内。
fn mac_bundle_data_dir(exe: &Path) -> Option<PathBuf> {
    let macos_dir = exe.parent()?;
    if macos_dir.file_name()?.to_string_lossy() != "MacOS" {
        return None;
    }
    let contents_dir = macos_dir.parent()?;
    if contents_dir.file_name()?.to_string_lossy() != "Contents" {
        return None;
    }
    let app_dir = contents_dir.parent()?;
    if app_dir.extension()?.to_string_lossy() != "app" {
        return None;
    }
    Some(app_dir.parent()?.join("data"))
}

/// 旧版 macOS 曾把数据写进包内 `Contents/MacOS/data`；这里复制迁移一次并保留旧目录。
pub fn migrate_legacy_macos_data(exe: &Path, target: &Path) -> std::io::Result<bool> {
    let Some(macos_dir) = exe.parent() else {
        return Ok(false);
    };
    let legacy = macos_dir.join("data");
    let legacy_state = legacy.join("workflow.json");
    if !legacy_state.exists() {
        return Ok(false);
    }
    fs::create_dir_all(target)?;
    let target_state = target.join("workflow.json");
    if !target_state.exists() {
        fs::copy(&legacy_state, &target_state)?;
    }
    Ok(true)
}

/// 按优先级解析数据目录。
pub fn resolve_data_dir(options: &DataDirOptions) -> DataDir {
    if let Some(explicit) = &options.explicit {
        return DataDir {
            path: explicit.clone(),
            source: DataDirSource::Explicit,
        };
    }

    if let Some(env_dir) = &options.env_dir {
        if is_writable(env_dir) {
            return DataDir {
                path: env_dir.clone(),
                source: DataDirSource::Env,
            };
        }
    }

    if !options.isolated {
        if let Some(app_dir) = &options.app_data_dir {
            return DataDir {
                path: app_dir.clone(),
                source: DataDirSource::App,
            };
        }
    }

    let exe = options
        .exe_path
        .clone()
        .or_else(|| options.app_exe_path.clone())
        .or_else(current_exe);

    if let Some(exe) = &exe {
        // AppImage：文件名以 .AppImage 结尾。
        let is_appimage = exe
            .file_name()
            .map(|name| name.to_string_lossy().to_lowercase().ends_with(".appimage"))
            .unwrap_or(false);
        if is_appimage {
            if let Some(parent) = exe.parent() {
                return DataDir {
                    path: parent.join("data"),
                    source: DataDirSource::AppImage,
                };
            }
        }

        // macOS 的 .app 包：数据写在包旁边的 data/。
        if let Some(bundle_dir) = mac_bundle_data_dir(exe) {
            return DataDir {
                path: bundle_dir,
                source: DataDirSource::MacBundle,
            };
        }

        // 便携版：可执行文件同目录的 data/。
        if let Some(parent) = exe.parent() {
            let candidate = parent.join("data");
            if is_writable(&candidate) {
                return DataDir {
                    path: candidate,
                    source: DataDirSource::Executable,
                };
            }
        }
    }

    if let Some(system) = system_data_dir() {
        return DataDir {
            path: system,
            source: DataDirSource::System,
        };
    }

    let temp = options
        .temp_dir
        .clone()
        .or_else(temp_data_dir)
        .unwrap_or_else(|| env::temp_dir().join("formatname"));
    DataDir {
        path: temp,
        source: DataDirSource::Temp,
    }
}

/// 按当前环境解析数据目录。
pub fn data_dir() -> DataDir {
    resolve_data_dir(&DataDirOptions {
        env_dir: env_data_dir(),
        exe_path: current_exe(),
        ..DataDirOptions::default()
    })
}

/// 独立状态目录（`--isolated`）：与安装版分开，避免互相覆盖。
pub fn isolated_data_dir() -> DataDir {
    let base = dirs::data_dir()
        .map(|dir| dir.join("fmn"))
        .or_else(|| env::temp_dir().map(|dir| dir.join("fmn")));
    DataDir {
        path: base.unwrap_or_else(|| env::temp_dir().join("fmn")),
        source: DataDirSource::Explicit,
    }
}

/// 数据目录下的状态文件路径。
pub fn state_file(data_dir: &Path) -> PathBuf {
    data_dir.join("workflow.json")
}

/// 数据目录下的锁文件路径。
pub fn lock_file(data_dir: &Path) -> PathBuf {
    data_dir.join(".lock")
}
