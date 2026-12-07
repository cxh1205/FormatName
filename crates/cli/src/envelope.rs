//! JSON 信封与退出码。
//!
//! 约定（手册 §7）：
//! - 成功：`{ "ok": true, "data": {...}, "meta": {...} }`；
//! - 失败：`{ "ok": false, "error": { "code", "message", "hint", "details" }, "meta": {...} }`；
//! - 退出码：0 成功、1 一般错误、2 用法错误、3 状态未就绪、4 计划含问题、
//!   5 执行部分失败、6 锁或权限、7 目标不存在、8 状态冲突。

use serde_json::{Value, json};

/// 退出码。
pub mod exit {
    pub const OK: i32 = 0;
    pub const ERROR: i32 = 1;
    pub const USAGE: i32 = 2;
    pub const BLOCKED: i32 = 3;
    pub const PLAN_PROBLEMS: i32 = 4;
    pub const PARTIAL_FAILURE: i32 = 5;
    pub const LOCKED: i32 = 6;
    pub const NOT_FOUND: i32 = 7;
    pub const CONFLICT: i32 = 8;
}

/// 按错误码推出退出码。
pub fn exit_code_for(code: &str) -> i32 {
    match code {
        "BLOCKED" => exit::BLOCKED,
        "USAGE" => exit::USAGE,
        "PLAN_PROBLEMS" => exit::PLAN_PROBLEMS,
        "PARTIAL_FAILURE" => exit::PARTIAL_FAILURE,
        "LOCKED" | "PERMISSION_DENIED" => exit::LOCKED,
        "NOT_FOUND" | "TARGET_MISSING" => exit::NOT_FOUND,
        "CONFLICT" | "STATE_CONFLICT" => exit::CONFLICT,
        _ => exit::ERROR,
    }
}

/// 运行上下文里的元信息。
#[derive(Debug, Clone, Default)]
pub struct Meta {
    pub version: String,
    pub state_source: String,
    pub data_dir: String,
}

impl Meta {
    /// 拼成 JSON 对象。
    pub fn to_json(&self) -> Value {
        json!({
            "version": self.version,
            "stateSource": self.state_source,
            "dataDir": self.data_dir,
        })
    }
}

/// 成功信封。
pub fn ok(data: Value, meta: &Meta) -> Value {
    json!({ "ok": true, "data": data, "meta": meta.to_json() })
}

/// 失败信封。
pub fn err(code: &str, message: &str, hint: Option<&str>, details: Value, meta: &Meta) -> Value {
    let mut error = json!({ "code": code, "message": message });
    if let Some(hint) = hint {
        error["hint"] = Value::String(hint.to_string());
    }
    if !details.is_null() {
        error["details"] = details;
    }
    json!({ "ok": false, "error": error, "meta": meta.to_json() })
}
