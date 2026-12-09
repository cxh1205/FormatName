//! 桌面端命令：每个 `engine` 方法一个命令。
//!
//! 硬约束（AGENTS.md §1.3）：
//! - 命令体只做**参数转换** + 调用 `formatname_core` / `formatname_platform`，
//!   **不含业务规则**；
//! - 错误只给**码**（`code`）+ 诊断说明（`message`），界面文案由前端按
//!   `spec/messages/*.json` 映射；
//! - 插件骨架（`plugin_bridge`）**不注册**到 `invoke_handler`，只保留类型。

pub mod format;
pub mod keywords;
pub mod list;
pub mod matching;
pub mod open;
pub mod plan;
pub mod plugin_bridge;
pub mod rename;
pub mod roster;
pub mod rules;
pub mod state;
pub mod system;

use formatname_platform::error::PlatformError;
use formatname_platform::state::StateError;
use serde::Serialize;

/// 命令错误：稳定的**码** + 诊断说明。
///
/// 前端把它映射成 `EngineError(code)`；`message` 只进日志，不直接展示。
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CommandError {
    /// 错误码：与契约 `EngineErrorCode` 同一组
    /// （`UNSUPPORTED` / `INVALID_INPUT` / `PARSE_FAILED` / `NOT_FOUND` /
    /// `CONFLICT` / `LOCKED` / `IO` / `INTERNAL`）。
    pub code: String,
    /// 诊断说明（给日志看）。
    pub message: String,
}

impl CommandError {
    /// 造一个命令错误。
    pub fn new(code: &str, message: impl Into<String>) -> Self {
        Self {
            code: code.to_string(),
            message: message.into(),
        }
    }
}

/// 平台层错误 → 命令错误。
///
/// `PlatformError` 的码是 `IO` / `NOT_FOUND` / `INVALID_INPUT` / `PERMISSION_DENIED`；
/// 契约里没有 `PERMISSION_DENIED`，统一归到 `IO`（权限问题本质是读写失败）。
pub fn platform_error(error: PlatformError) -> CommandError {
    let code = match error {
        PlatformError::Io(_) => "IO",
        PlatformError::NotFound(_) => "NOT_FOUND",
        PlatformError::InvalidInput(_) => "INVALID_INPUT",
        PlatformError::PermissionDenied(_) => "IO",
    };
    CommandError::new(code, error.message())
}

/// 状态层错误 → 命令错误（锁超时 → `LOCKED`，版本冲突 → `CONFLICT`）。
pub fn state_error(error: StateError) -> CommandError {
    match error {
        StateError::Io(message) => CommandError::new("IO", message),
        StateError::Locked => CommandError::new("LOCKED", "状态文件被占用，请稍后重试"),
        StateError::Conflict { current, expected } => CommandError::new(
            "CONFLICT",
            format!("状态版本冲突：文件里是 {current}，预期 {expected}"),
        ),
        StateError::Invalid(message) => CommandError::new("INVALID_INPUT", message),
    }
}
