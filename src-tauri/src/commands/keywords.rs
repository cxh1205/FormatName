//! 第 2 步：列统计与关键词推荐。
//!
//! 规则全部来自 `formatname_core`；这里只做参数转换。

use formatname_core::keyword_policy::{KeywordPolicyInput, recommend_keywords as core_recommend_keywords};
use formatname_core::keywords::column_stats as core_column_stats;
use formatname_core::types::{KeywordPolicy, KeywordRecommendation, RosterColumnStats, RosterData};

use super::CommandError;

/// 列统计。
#[tauri::command]
pub fn column_stats(roster: RosterData) -> Result<Vec<RosterColumnStats>, CommandError> {
    Ok(core_column_stats(&roster))
}

/// 关键词推荐。
///
/// `policy` 省略时用默认值；给出时**逐字段覆盖**默认值（spec/keyword-policy.md §2.1）。
#[tauri::command]
pub fn recommend_keywords(
    stats: Vec<RosterColumnStats>,
    policy: Option<KeywordPolicyInput>,
) -> Result<KeywordRecommendation, CommandError> {
    Ok(core_recommend_keywords(&stats, policy.as_ref()))
}

/// 给前端用的默认策略（设置页可以展示当前阈值）。
#[tauri::command]
pub fn default_keyword_policy() -> Result<KeywordPolicy, CommandError> {
    Ok(KeywordPolicy::default())
}
