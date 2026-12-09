//! 平台信息与桌面专属能力。
//!
//! - `os_kind`：真实的操作系统（桌面端用系统 API，不用 UA 猜）；
//! - `pick_folder`：目录选择框；
//! - `cli_status`：已安装的桌面版与 fmn 下载链接（设置页的 fmn 引导）。

use formatname_platform::discovery::detect_app;
use formatname_platform::release_assets::{asset_url, release_page_url};
use serde::Serialize;

use super::CommandError;

/// 当前操作系统。
#[tauri::command]
pub fn os_kind() -> Result<String, CommandError> {
    Ok(formatname_platform::release_assets::current_os()
        .map(|kind| match kind {
            formatname_core::types::OSKind::Windows => "windows",
            formatname_core::types::OSKind::Macos => "macos",
            formatname_core::types::OSKind::Linux => "linux",
        })
        .unwrap_or("windows")
        .to_string())
}

/// 目录选择框（仅桌面端有）。
#[tauri::command]
pub async fn pick_folder(
    app: tauri::AppHandle,
    title: Option<String>,
) -> Result<Option<String>, CommandError> {
    use tauri_plugin_dialog::DialogExt;

    let builder = app.dialog().file();
    let builder = match title {
        Some(title) => builder.set_title(title),
        None => builder,
    };
    let picked = builder.blocking_pick_folder();
    Ok(picked.map(|path| path.to_string()))
}

/// fmn 状态：设置页的「命令行 fmn」区块用。
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct CliStatus {
    /// 是否检测到已安装的 FormatName 桌面版。
    pub found: bool,
    /// 桌面版可执行文件路径。
    #[serde(skip_serializing_if = "Option::is_none")]
    pub path: Option<String>,
    /// 桌面版版本。
    #[serde(skip_serializing_if = "Option::is_none")]
    pub version: Option<String>,
    /// 当前应用版本（期望的 CLI 版本）。
    pub expected_version: String,
    /// 当前平台的 fmn 下载地址。
    pub download_url: String,
    /// Release 页面地址。
    pub release_url: String,
    /// 安装提示。
    pub install_hint: Vec<String>,
}

/// fmn 状态（探测 + 下载链接）。
#[tauri::command]
pub fn cli_status() -> Result<CliStatus, CommandError> {
    let version = env!("CARGO_PKG_VERSION").to_string();
    let os = formatname_platform::release_assets::current_os()
        .unwrap_or(formatname_core::types::OSKind::Windows);
    let arch = formatname_platform::release_assets::current_arch();
    let download_url = asset_url(&version, os, arch).unwrap_or_else(release_page_url);
    let install_hint = vec![
        "把 fmn 放进 PATH（Windows：把解压目录加进 PATH 后用 setx PATH 确认）。".to_string(),
        "装好后运行 fmn doctor 自检，并用 fmn status 确认与桌面端共用同一份状态。".to_string(),
    ];

    let app = detect_app();
    Ok(CliStatus {
        found: app.is_some(),
        path: app
            .as_ref()
            .map(|found| found.exe.to_string_lossy().into_owned()),
        version: app.as_ref().and_then(|found| found.version.clone()),
        expected_version: version,
        download_url,
        release_url: release_page_url(),
        install_hint,
    })
}
