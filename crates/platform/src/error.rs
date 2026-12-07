//! 平台层的错误类型。
//!
//! 只给**码**与说明，不给 UI 文案（文案由外壳按 `spec/messages/*.json` 映射）。
//! 错误码与 CLI 信封的 `error.code` 对齐：
//! `IO` / `NOT_FOUND` / `INVALID_INPUT` / `PERMISSION_DENIED`。

/// 平台层错误。
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum PlatformError {
    /// 读写失败。
    Io(String),
    /// 目标不存在（目录、文件、manifest）。
    NotFound(String),
    /// 参数不合法（非法文件名、未知排序方式、非法 glob）。
    InvalidInput(String),
    /// 权限不足。
    PermissionDenied(String),
}

impl PlatformError {
    /// 稳定的错误码。
    pub fn code(&self) -> &'static str {
        match self {
            PlatformError::Io(_) => "IO",
            PlatformError::NotFound(_) => "NOT_FOUND",
            PlatformError::InvalidInput(_) => "INVALID_INPUT",
            PlatformError::PermissionDenied(_) => "PERMISSION_DENIED",
        }
    }

    /// 错误说明。
    pub fn message(&self) -> &str {
        match self {
            PlatformError::Io(message)
            | PlatformError::NotFound(message)
            | PlatformError::InvalidInput(message)
            | PlatformError::PermissionDenied(message) => message,
        }
    }
}

impl std::fmt::Display for PlatformError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(formatter, "{}：{}", self.code(), self.message())
    }
}

impl std::error::Error for PlatformError {}
