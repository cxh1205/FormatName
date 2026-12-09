//! 打开外部链接（用户显式动作）。
//!
//! 只允许 http / https：其它协议一律拒绝，避免被用来调起本地程序。

use super::CommandError;

/// 打开一个外部链接。
///
/// 唯一的网络动作，且只发生在用户显式点击时（下载 fmn、打开发布页）。
#[tauri::command]
pub async fn open_url(app: tauri::AppHandle, url: String) -> Result<(), CommandError> {
    if !(url.starts_with("https://") || url.starts_with("http://")) {
        return Err(CommandError::new(
            "INVALID_INPUT",
            "只允许打开 http / https 链接",
        ));
    }
    use tauri_plugin_opener::OpenerExt;
    app.opener()
        .open_url(url, None::<&str>)
        .map_err(|error| CommandError::new("IO", format!("打开链接失败：{error}")))
}
