//! 持久化：读写工作流状态。
//!
//! 实际读写在 `formatname_platform::state`（带 `.lock`、原子替换与 revision 校验），
//! 桌面端与 `fmn` 共用同一个状态文件。

use formatname_core::types::WorkflowState;
use formatname_platform::data_dir::{data_dir, state_file};
use formatname_platform::state::{
    clear_state as platform_clear_state, load_state as platform_load_state,
    save_state as platform_save_state,
};

use super::{state_error, CommandError};

/// 读取状态文件；不存在或内容非法时返回 `null`。
#[tauri::command]
pub fn load_state() -> Result<Option<WorkflowState>, CommandError> {
    platform_load_state(&state_file(&data_dir().path)).map_err(state_error)
}

/// 写入状态文件。
///
/// `expected_revision` 给出时做并发校验：文件里的 revision 更新则返回 `CONFLICT`，
/// 前端收到后重新载入状态再继续。
#[tauri::command]
pub fn save_state(
    state: WorkflowState,
    expected_revision: Option<u64>,
) -> Result<u64, CommandError> {
    platform_save_state(&state_file(&data_dir().path), &state, expected_revision)
        .map_err(state_error)
}

/// 清空状态文件。
#[tauri::command]
pub fn clear_state() -> Result<(), CommandError> {
    platform_clear_state(&state_file(&data_dir().path))
        .map_err(state_error)
}
