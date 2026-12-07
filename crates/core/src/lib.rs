//! FormatName 领域核心（纯逻辑）。
//!
//! 本 crate 只做纯计算：花名册规范化、列统计、关键词推荐、匹配、命名、
//! 重命名计划、shell 命令生成、工作流规则与状态净化。
//!
//! 硬约束（见 AGENTS.md §1）：
//! - 零文件 IO、零平台 API、零平台条件编译；
//! - 零 UI 文案：只返回码，文案由外壳按 `spec/messages/*.json` 映射。

pub mod file_list;
pub mod filename;
pub mod fingerprint;
pub mod keyword_policy;
pub mod keywords;
pub mod matching;
pub mod naming;
pub mod natural_sort;
pub mod rename_plan;
pub mod roster;
pub mod shell;
pub mod state;
pub mod text;
pub mod types;
pub mod workflow_rules;
pub mod xlsx;

pub use types::*;
