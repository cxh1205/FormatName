//! 插件外部二进制调用骨架（**预留，不实现**）。
//!
//! 硬约束（AGENTS.md §1.5、§8）：
//! - 插件接口只保留**类型**与骨架，**不注册命令、不接入任何流程**；
//! - 预留方向是「不同的文件名 / 文档内容检索逻辑」，
//!   接口形状为 `run(files, roster, keywords, options) -> SearchCandidate[]`；
//! - Web 端不实现插件，`capabilities.plugins` 恒为 `false`。
//!
//! 这个文件里的函数**不会**出现在 `invoke_handler` 里。

use serde::{Deserialize, Serialize};

/// 插件的调用请求（骨架）。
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

/// 插件的调用结果（骨架）。
#[allow(dead_code)]
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RunPluginResponse {
    pub stdout: String,
    pub stderr: String,
    pub code: Option<i32>,
}

/// 插件的检索候选（骨架，未来的内容检索接口）。
#[allow(dead_code)]
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SearchCandidate {
    pub file_name: String,
    pub score: f64,
    pub matched_row: Option<usize>,
}

/// 执行插件二进制。
///
/// 恒返回错误：插件**没有**注册到 Tauri 的命令表，也没有任何流程会调用它。
#[allow(dead_code)]
pub fn run_plugin(_request: RunPluginRequest) -> Result<RunPluginResponse, String> {
    Err("插件接口只是骨架：内容检索接入是以后的事".to_string())
}
