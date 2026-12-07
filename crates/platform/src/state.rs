//! 状态文件读写（`workflow.json`）。
//!
//! 规则（AGENTS.md §5.2）：
//! - 文件里就是状态对象本身，带 `revision`（单调递增）与 `updatedAt`（ISO 8601）；
//! - 写入 = 临时文件 + `rename` 原子替换；
//! - 写入前取 `.lock`（`create_new` + 重试 + 5 秒超时 → `LOCKED`）；
//! - `save_state(state, expected_revision)`：文件 revision 大于 expected 时返回 `CONFLICT`。

use std::fs::{self, File, OpenOptions};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::thread::sleep;
use std::time::{Duration, Instant};

use formatname_core::state::sanitize_state;
use formatname_core::types::WorkflowState;

use crate::data_dir::lock_file;

/// 锁的默认等待时间。
pub const LOCK_TIMEOUT: Duration = Duration::from_secs(5);

/// 状态来源，用于诊断输出。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StateSource {
    /// 复用已安装桌面版的状态。
    App,
    /// 独立状态（`--isolated`）。
    Isolated,
    /// 显式指定的数据目录。
    DataDir,
}

impl StateSource {
    /// 稳定的短标识，写进 JSON 输出。
    pub fn as_str(self) -> &'static str {
        match self {
            StateSource::App => "app",
            StateSource::Isolated => "isolated",
            StateSource::DataDir => "data-dir",
        }
    }
}

/// 状态读写失败的原因（只给码，不给文案）。
#[derive(Debug)]
pub enum StateError {
    /// 读写失败。
    Io(String),
    /// 锁超时。
    Locked,
    /// 版本冲突：文件里的 revision 比预期的新。
    Conflict { current: u64, expected: u64 },
    /// 状态内容不合法。
    Invalid(String),
}

impl StateError {
    /// 稳定的错误码。
    pub fn code(&self) -> &'static str {
        match self {
            StateError::Io(_) => "IO",
            StateError::Locked => "LOCKED",
            StateError::Conflict { .. } => "CONFLICT",
            StateError::Invalid(_) => "INVALID_INPUT",
        }
    }
}

impl std::fmt::Display for StateError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(formatter, "{}", self.code())
    }
}

/// 咨询锁：`.lock` 文件，进程退出或写盘结束自动释放。
#[derive(Debug)]
pub struct StateLock {
    path: PathBuf,
}

impl StateLock {
    /// 取锁；超时返回 [`StateError::Locked`]。
    pub fn acquire(data_dir: &Path) -> Result<Self, StateError> {
        Self::acquire_with_timeout(data_dir, LOCK_TIMEOUT)
    }

    /// 取锁，可自定义超时。
    pub fn acquire_with_timeout(data_dir: &Path, timeout: Duration) -> Result<Self, StateError> {
        fs::create_dir_all(data_dir).map_err(|error| StateError::Io(error.to_string()))?;
        let path = lock_file(data_dir);
        let started = Instant::now();
        loop {
            match OpenOptions::new().write(true).create_new(true).open(&path) {
                Ok(mut file) => {
                    let _ = file.write_all(b"formatname lock\n");
                    return Ok(StateLock { path });
                }
                Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => {
                    if started.elapsed() >= timeout {
                        return Err(StateError::Locked);
                    }
                    sleep(Duration::from_millis(50));
                }
                Err(error) => return Err(StateError::Io(error.to_string())),
            }
        }
    }

    /// 锁文件路径。
    pub fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for StateLock {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.path);
    }
}

/// 当前时间（ISO 8601，秒精度）。
pub fn now_iso8601() -> String {
    chrono::Utc::now().format("%Y-%m-%dT%H:%M:%SZ").to_string()
}

/// 读取状态文件；文件不存在或内容不合法时返回 `Ok(None)`。
pub fn load_state(path: &Path) -> Result<Option<WorkflowState>, StateError> {
    let text = match fs::read_to_string(path) {
        Ok(text) => text,
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(None),
        Err(error) => return Err(StateError::Io(error.to_string())),
    };
    let value: serde_json::Value = match serde_json::from_str(&text) {
        Ok(value) => value,
        Err(_) => return Ok(None),
    };
    Ok(sanitize_state(&value))
}

/// 读取状态文件里的 `revision`（文件不存在时返回 0）。
pub fn current_revision(path: &Path) -> u64 {
    let Ok(Some(state)) = load_state(path) else {
        return 0;
    };
    state.revision
}

/// 写入状态：取锁 → 校验 revision → 原子替换。
///
/// `expected_revision` 为 `Some` 时，文件里的 revision 大于它就返回 [`StateError::Conflict`]。
/// 返回写入后的新 revision。
pub fn save_state(
    path: &Path,
    state: &WorkflowState,
    expected_revision: Option<u64>,
) -> Result<u64, StateError> {
    let data_dir = path.parent().unwrap_or_else(|| Path::new("."));
    let _lock = StateLock::acquire(data_dir)?;

    let current = current_revision(path);
    if let Some(expected) = expected_revision
        && current > expected
    {
        return Err(StateError::Conflict { current, expected });
    }

    let mut next = state.clone();
    next.revision = current + 1;
    next.updated_at = now_iso8601();

    let text = serde_json::to_string_pretty(&next)
        .map_err(|error| StateError::Invalid(error.to_string()))?;

    fs::create_dir_all(data_dir).map_err(|error| StateError::Io(error.to_string()))?;
    let temp = path.with_extension("json.tmp");
    {
        let mut file = File::create(&temp).map_err(|error| StateError::Io(error.to_string()))?;
        file.write_all(text.as_bytes())
            .map_err(|error| StateError::Io(error.to_string()))?;
        file.sync_all()
            .map_err(|error| StateError::Io(error.to_string()))?;
    }
    fs::rename(&temp, path).map_err(|error| StateError::Io(error.to_string()))?;

    Ok(next.revision)
}

/// 删除状态文件（不存在也算成功）。
pub fn clear_state(path: &Path) -> Result<(), StateError> {
    match fs::remove_file(path) {
        Ok(()) => Ok(()),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => Ok(()),
        Err(error) => Err(StateError::Io(error.to_string())),
    }
}
