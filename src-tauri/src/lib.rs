//! 桌面端外壳（薄命令层）。
//!
//! 硬约束（AGENTS.md §1.3、§3）：
//! - **每个 `engine` 方法对应一个 `#[tauri::command]`**，命令体只做参数转换 +
//!   调用 `formatname_core` / `formatname_platform`，**不含业务规则**；
//! - `invoke_handler` 只注册这些命令；
//! - 领域规则一律来自 `crates/core`，平台差异（目录、状态文件、重命名、探测）一律来自
//!   `crates/platform`，外壳不重复实现；
//! - 错误只给**码**（`{ code, message }`），界面文案由前端按 `spec/messages/*.json` 映射。

mod commands;

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        // 平台识别与文件夹选择：两者的权限在 capabilities/default.json 中声明。
        .plugin(tauri_plugin_os::init())
        .plugin(tauri_plugin_dialog::init())
        // 打开外部链接（下载 fmn、打开发布页）：权限在 capabilities/default.json 声明。
        .plugin(tauri_plugin_opener::init())
        .setup(|app| {
            if cfg!(debug_assertions) {
                app.handle().plugin(
                    tauri_plugin_log::Builder::default()
                        .level(log::LevelFilter::Info)
                        .build(),
                )?;
            }
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            // 平台信息
            commands::system::os_kind,
            commands::system::pick_folder,
            commands::system::cli_status,
            commands::open::open_url,
            // 第 1 步：花名册
            commands::roster::parse_roster_file,
            commands::roster::parse_roster_text,
            commands::roster::parse_roster_table,
            commands::roster::roster_fingerprint,
            // 第 2 步：关键词
            commands::keywords::column_stats,
            commands::keywords::recommend_keywords,
            commands::keywords::default_keyword_policy,
            commands::keywords::duplicate_value_groups,
            // 第 3 步：格式
            commands::format::default_format_segments,
            commands::format::describe_format,
            commands::format::build_name_previews,
            // 第 4 步：文件来源
            commands::list::list_folder,
            commands::list::parse_file_list,
            // 第 5 步：匹配
            commands::matching::match_files,
            // 第 6 步：计划与命令
            commands::plan::build_rename_plan,
            commands::plan::generate_rename_commands,
            commands::plan::generate_list_commands,
            commands::rename::rename_files,
            commands::rename::undo_rename,
            // 工作流规则
            commands::rules::evaluate,
            commands::rules::reset_after_roster_change,
            commands::rules::reset_after_keyword_change,
            commands::rules::reset_after_format_change,
            commands::rules::reset_after_file_source_change,
            commands::rules::sanitize_state,
            // 持久化
            commands::state::load_state,
            commands::state::save_state,
            commands::state::clear_state,
        ])
        .run(tauri::generate_context!())
        .expect("error while building tauri application");
}
