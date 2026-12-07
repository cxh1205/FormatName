//! 界面偏好设置（`<data dir>/settings.json`）。
//!
//! 规则（AGENTS.md §5.2）：
//! - 文件名固定为 `settings.json`，与 `workflow.json` 同在数据目录；
//! - 只存界面偏好：语言 / 主题 / 主色 / shell；**缺省即缺省**（`None` 表示跟随系统或默认值）；
//! - 写入 = 临时文件 + `rename` 原子替换；
//! - 文件缺失或损坏时**不报错**，返回默认设置（保证界面能起来）。
//!
//! 本模块只做 IO 与序列化，不含界面文案。

use std::fs::{self, File};
use std::io::Write;
use std::path::{Path, PathBuf};

use serde::{Deserialize, Serialize};

/// 平台层错误：定义在 `crate::error`，本模块与 `release_assets` 共用同一个枚举。
pub use crate::error::PlatformError;

/// 设置文件名。
pub const SETTINGS_FILE: &str = "settings.json";

/// 界面偏好。
///
/// 字段全为可选：`None` 表示「没设过」，由外壳按默认值 / 系统设置决定。
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", default)]
pub struct Settings {
    /// 界面语言（如 `zh-CN` / `zh-TW` / `en`）。
    pub locale: Option<String>,
    /// 主题（`light` / `dark` / `system`）。
    pub theme: Option<String>,
    /// 主色（`#rrggbb`）。
    pub accent: Option<String>,
    /// 默认 shell（`powershell` / `cmd` / `bash` / `zsh` / `fish`）。
    pub shell: Option<String>,
}

/// 设置文件的完整路径。
pub fn settings_path(data_dir: &Path) -> PathBuf {
    data_dir.join(SETTINGS_FILE)
}

/// 读取界面偏好。
///
/// 文件不存在、读不出来或内容损坏时返回默认设置（不报错）。
pub fn load_settings(data_dir: &Path) -> Settings {
    let path = settings_path(data_dir);
    let Ok(text) = fs::read_to_string(&path) else {
        return Settings::default();
    };
    serde_json::from_str(&text).unwrap_or_default()
}

/// 写入界面偏好（原子替换）。
///
/// 目录不存在会先创建；写临时文件再 `rename` 覆盖，避免半截文件。
pub fn save_settings(data_dir: &Path, settings: &Settings) -> Result<(), PlatformError> {
    let path = settings_path(data_dir);
    let mut text = serde_json::to_string_pretty(settings)
        .map_err(|error| PlatformError::InvalidInput(format!("设置无法序列化：{error}")))?;
    text.push('\n');

    fs::create_dir_all(data_dir)
        .map_err(|error| PlatformError::Io(format!("无法创建设置目录：{error}")))?;

    let temp = path.with_extension("json.tmp");
    {
        let mut file = File::create(&temp)
            .map_err(|error| PlatformError::Io(format!("无法写入临时设置文件：{error}")))?;
        file.write_all(text.as_bytes())
            .map_err(|error| PlatformError::Io(format!("无法写入临时设置文件：{error}")))?;
        file.sync_all()
            .map_err(|error| PlatformError::Io(format!("无法写入临时设置文件：{error}")))?;
    }
    fs::rename(&temp, &path)
        .map_err(|error| PlatformError::Io(format!("无法替换设置文件：{error}")))?;

    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::atomic::{AtomicU64, Ordering};

    static COUNTER: AtomicU64 = AtomicU64::new(0);

    /// 临时目录的兜底根目录：系统临时目录被沙箱挡住时用 cargo 的 `target/tmp`。
    ///
    /// `CARGO_TARGET_TMPDIR` 只在集成测试目标里被 cargo 设置，lib 单测拿不到，
    /// 因此这里退回 workspace 的 `target/tmp`。
    fn temp_root() -> PathBuf {
        if let Some(dir) = option_env!("CARGO_TARGET_TMPDIR") {
            return PathBuf::from(dir);
        }
        Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("..")
            .join("..")
            .join("target")
            .join("tmp")
    }

    /// 造一个唯一的临时目录。
    fn temp_dir(name: &str) -> PathBuf {
        let index = COUNTER.fetch_add(1, Ordering::Relaxed);
        let nanos = std::time::SystemTime::now()
            .duration_since(std::time::SystemTime::UNIX_EPOCH)
            .map(|elapsed| elapsed.as_nanos())
            .unwrap_or_default();
        let name = format!(
            "formatname-platform-settings-{name}-{}-{index}-{nanos}",
            std::process::id()
        );
        for candidate in [std::env::temp_dir().join(&name), temp_root().join(&name)] {
            if fs::create_dir_all(&candidate).is_ok() {
                return candidate;
            }
        }
        panic!("创建临时目录失败");
    }

    fn sample() -> Settings {
        Settings {
            locale: Some("zh-CN".to_string()),
            theme: Some("dark".to_string()),
            accent: Some("#7c5cff".to_string()),
            shell: Some("powershell".to_string()),
        }
    }

    #[test]
    fn missing_file_returns_defaults() {
        let dir = temp_dir("missing");
        let settings = load_settings(&dir);
        assert_eq!(settings, Settings::default());
        assert_eq!(settings.locale, None);
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn settings_round_trip() {
        let dir = temp_dir("round-trip");
        save_settings(&dir, &sample()).expect("写入设置");
        assert_eq!(load_settings(&dir), sample());
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn file_name_is_settings_json() {
        let dir = temp_dir("file-name");
        save_settings(&dir, &sample()).expect("写入设置");
        assert!(dir.join("settings.json").exists());
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn save_creates_the_data_dir() {
        let dir = temp_dir("create-dir").join("nested");
        save_settings(&dir, &sample()).expect("写入设置");
        assert!(dir.join("settings.json").exists());
        let _ = fs::remove_dir_all(dir.parent().expect("父目录"));
    }

    #[test]
    fn save_is_atomic_and_leaves_no_temp_file() {
        let dir = temp_dir("atomic");
        save_settings(&dir, &sample()).expect("写入设置");
        let leftovers: Vec<String> = fs::read_dir(&dir)
            .expect("读取目录")
            .filter_map(|entry| entry.ok())
            .map(|entry| entry.file_name().to_string_lossy().into_owned())
            .filter(|name| name.ends_with(".tmp"))
            .collect();
        assert!(leftovers.is_empty(), "不该留下临时文件：{leftovers:?}");
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn broken_file_returns_defaults() {
        let dir = temp_dir("broken");
        fs::write(dir.join("settings.json"), "{ not json").expect("写入坏文件");
        assert_eq!(load_settings(&dir), Settings::default());
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn non_object_file_returns_defaults() {
        let dir = temp_dir("non-object");
        fs::write(dir.join("settings.json"), "[]").expect("写入坏文件");
        assert_eq!(load_settings(&dir), Settings::default());
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn partial_file_keeps_known_fields_only() {
        let dir = temp_dir("partial");
        fs::write(dir.join("settings.json"), r#"{"locale":"en","unknown":1}"#)
            .expect("写入部分字段");
        let settings = load_settings(&dir);
        assert_eq!(settings.locale.as_deref(), Some("en"));
        assert_eq!(settings.theme, None);
        assert_eq!(settings.accent, None);
        assert_eq!(settings.shell, None);
        let _ = fs::remove_dir_all(&dir);
    }

    #[test]
    fn saved_file_is_readable_json() {
        let dir = temp_dir("readable");
        save_settings(&dir, &sample()).expect("写入设置");
        let text = fs::read_to_string(dir.join("settings.json")).expect("读取设置");
        let value: serde_json::Value = serde_json::from_str(&text).expect("是合法 JSON");
        assert_eq!(value["locale"], serde_json::json!("zh-CN"));
        assert_eq!(value["theme"], serde_json::json!("dark"));
        let _ = fs::remove_dir_all(&dir);
    }
}
