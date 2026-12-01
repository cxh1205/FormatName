mod commands;
mod state;

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        // 平台识别与文件夹选择：两者的权限在 capabilities/default.json 中声明。
        .plugin(tauri_plugin_os::init())
        .plugin(tauri_plugin_dialog::init())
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
            state::load_state,
            state::save_state,
            state::clear_state,
            commands::list::list_files,
            commands::rename::rename_files,
        ])
        .run(tauri::generate_context!())
        .expect("error while building tauri application");
}
