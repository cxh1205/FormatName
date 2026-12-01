//! 插件外部二进制调用骨架。
//!
//! 3.0 只把命令签名定下来，**不注册到 invoke_handler**：
//! 内容识别接入是 3.1 及以后的事。这样 3.1 接入时不需要改动前端接口。

use serde::{Deserialize, Serialize};

#[allow(dead_code)]
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RunPluginRequest {
    pub plugin_id: String,
    pub binary_path: String,
    pub file_path: String,
    #[serde(default)]
    pub args: Vec<String>,
}

#[allow(dead_code)]
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RunPluginResponse {
    pub stdout: String,
    pub stderr: String,
    pub code: Option<i32>,
}

/// 执行插件二进制。3.0 中恒返回错误，且没有注册到 Tauri 的命令表。
#[allow(dead_code)]
pub fn run_plugin(_request: RunPluginRequest) -> Result<RunPluginResponse, String> {
    Err("3.0 未启用插件调用：内容识别接入是 3.1 及以后的事".to_string())
}
