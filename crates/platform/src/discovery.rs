//! 已安装桌面版探测（CLI 与设置页共用）。
//!
//! 探测顺序（手册 §3.6）：
//!
//! | 平台 | 顺序 |
//! | :--- | :--- |
//! | Windows | 注册表 `HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\*`（NSIS currentUser）的 `InstallLocation` / `DisplayIcon` → `%LOCALAPPDATA%\Programs\FormatName\FormatName.exe` → `%ProgramFiles%\FormatName\FormatName.exe` |
//! | macOS | `/Applications/FormatName.app` → `~/Applications/FormatName.app` |
//! | Linux | `/usr/share/formatname` → `/opt/formatname` → `~/.local/share/formatname` → `APPIMAGE` 环境变量 |
//!
//! 版本：Windows 读可执行文件的版本资源（`version.dll`，不引新依赖），
//! macOS 读 `Info.plist` 的 `CFBundleShortVersionString`，Linux 读不到时返回 `None`。
//!
//! 数据目录沿用 `data_dir.rs` 的规则：便携版 = 可执行文件同级的 `data/`，
//! macOS = `.app` **旁边**的 `data/`，否则是系统标准路径 `com.formatname.app`。

use std::env;
use std::path::{Path, PathBuf};

#[cfg(target_os = "macos")]
use std::fs;

pub use crate::error::PlatformError;

/// 应用名。
pub const APP_NAME: &str = "FormatName";

/// 应用标识符（与 `data_dir.rs` 一致）。
pub const APP_IDENTIFIER: &str = "com.formatname.app";

/// 探测到的已安装桌面版。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DetectedApp {
    /// 应用名。
    pub name: String,
    /// 可执行文件路径。
    pub exe: PathBuf,
    /// 安装版的数据目录（判断不出来时为 `None`）。
    pub data_dir: Option<PathBuf>,
    /// 版本号（读不到时为 `None`）。
    pub version: Option<String>,
    /// 探测来源：`registry` / `path` / `env`。
    pub source: String,
}

/// 探测已安装的桌面版；探测不到返回 `None`（不报错）。
pub fn detect_app() -> Option<DetectedApp> {
    detect_impl()
}

/// 组装探测结果（版本与数据目录按平台补齐）。
fn build(name: &str, exe: PathBuf, source: &str) -> DetectedApp {
    DetectedApp {
        name: name.to_string(),
        data_dir: data_dir_for_exe(&exe),
        version: read_version(&exe),
        exe,
        source: source.to_string(),
    }
}

/// macOS 的 `.app` 包：数据目录取 `.app` **旁边**的 `data/`。
fn mac_bundle_data_dir(exe: &Path) -> Option<PathBuf> {
    let macos_dir = exe.parent()?;
    if macos_dir.file_name()?.to_string_lossy() != "MacOS" {
        return None;
    }
    let contents_dir = macos_dir.parent()?;
    if contents_dir.file_name()?.to_string_lossy() != "Contents" {
        return None;
    }
    let bundle_dir = contents_dir.parent()?;
    if bundle_dir.extension()?.to_string_lossy() != "app" {
        return None;
    }
    Some(bundle_dir.parent()?.join("data"))
}

/// 已知安装版的数据目录。
pub fn data_dir_for_exe(exe: &Path) -> Option<PathBuf> {
    let parent = exe.parent()?;
    if let Some(dir) = mac_bundle_data_dir(exe) {
        return Some(dir);
    }
    // AppImage：`.AppImage` 所在目录的 `data/`。
    let is_appimage = exe
        .file_name()
        .map(|name| name.to_string_lossy().to_lowercase().ends_with(".appimage"))
        .unwrap_or(false);
    if is_appimage {
        return Some(parent.join("data"));
    }
    // 便携版：可执行文件同目录的 `data/`。
    let candidate = parent.join("data");
    if candidate.is_dir() {
        return Some(candidate);
    }
    // 系统标准路径。
    dirs::data_dir().map(|dir| dir.join(APP_IDENTIFIER))
}

// ---------------------------------------------------------------- Windows

#[cfg(target_os = "windows")]
fn detect_impl() -> Option<DetectedApp> {
    if let Some(found) = detect_from_registry() {
        return Some(found);
    }
    for candidate in windows_candidates() {
        if candidate.is_file() {
            return Some(build(APP_NAME, candidate, "path"));
        }
    }
    None
}

#[cfg(target_os = "windows")]
fn windows_candidates() -> Vec<PathBuf> {
    let mut candidates = Vec::new();
    if let Some(local) = env::var_os("LOCALAPPDATA") {
        candidates.push(
            PathBuf::from(local)
                .join("Programs")
                .join(APP_NAME)
                .join(format!("{APP_NAME}.exe")),
        );
    }
    if let Some(program_files) = env::var_os("ProgramFiles") {
        candidates.push(
            PathBuf::from(program_files)
                .join(APP_NAME)
                .join(format!("{APP_NAME}.exe")),
        );
    }
    if let Some(program_files_x86) = env::var_os("ProgramFiles(x86)") {
        candidates.push(
            PathBuf::from(program_files_x86)
                .join(APP_NAME)
                .join(format!("{APP_NAME}.exe")),
        );
    }
    candidates
}

/// 注册表里的卸载项（NSIS currentUser 安装）。
#[cfg(target_os = "windows")]
fn detect_from_registry() -> Option<DetectedApp> {
    use winreg::RegKey;
    use winreg::enums::{HKEY_CURRENT_USER, KEY_READ};

    let root = RegKey::predef(HKEY_CURRENT_USER);
    let Ok(uninstall) = root.open_subkey_with_flags(
        r"Software\Microsoft\Windows\CurrentVersion\Uninstall",
        KEY_READ,
    ) else {
        return None;
    };

    for key_name in uninstall.enum_keys().flatten() {
        let Ok(subkey) = uninstall.open_subkey_with_flags(&key_name, KEY_READ) else {
            continue;
        };
        let display_name: Option<String> = subkey.get_value("DisplayName").ok();
        let belongs = display_name
            .as_deref()
            .map(|name| name.contains(APP_NAME))
            .unwrap_or(false);
        if !belongs {
            continue;
        }
        let version: Option<String> = subkey.get_value("DisplayVersion").ok();
        let exe = subkey
            .get_value::<String, _>("InstallLocation")
            .ok()
            .map(|location| PathBuf::from(location.trim()).join(format!("{APP_NAME}.exe")))
            .filter(|path| path.is_file())
            .or_else(|| {
                subkey
                    .get_value::<String, _>("DisplayIcon")
                    .ok()
                    .and_then(|icon| exe_from_display_icon(&icon))
            })
            .filter(|path| path.is_file());
        let Some(exe) = exe else {
            continue;
        };
        let mut app = build(APP_NAME, exe, "registry");
        if app.version.is_none() {
            app.version = version;
        }
        return Some(app);
    }
    None
}

/// `DisplayIcon` 形如 `C:\path\FormatName.exe,0`。
#[cfg(target_os = "windows")]
fn exe_from_display_icon(icon: &str) -> Option<PathBuf> {
    let trimmed = icon.trim();
    if trimmed.is_empty() {
        return None;
    }
    let path = match trimmed.rsplit_once(',') {
        Some((path, index)) if index.trim().parse::<i32>().is_ok() => path.trim(),
        _ => trimmed,
    };
    if path.is_empty() {
        return None;
    }
    let path = PathBuf::from(path);
    if path.is_file() { Some(path) } else { None }
}

/// 读可执行文件的版本资源（`version.dll`；读不到返回 `None`）。
#[cfg(target_os = "windows")]
fn read_version(exe: &Path) -> Option<String> {
    win_version::file_version(exe)
}

#[cfg(target_os = "windows")]
mod win_version {
    use std::ffi::c_void;
    use std::os::windows::ffi::OsStrExt;
    use std::path::Path;

    #[link(name = "version")]
    unsafe extern "system" {
        fn GetFileVersionInfoSizeW(lp_filename: *const u16, lp_handle: *mut u32) -> u32;
        fn GetFileVersionInfoW(
            lp_filename: *const u16,
            dw_handle: u32,
            dw_len: u32,
            lp_data: *mut u8,
        ) -> i32;
        fn VerQueryValueW(
            lp_block: *const c_void,
            lp_sub_block: *const u16,
            lp_buffer: *mut *mut c_void,
            pu_len: *mut u32,
        ) -> i32;
    }

    /// `VS_FIXEDFILEINFO`（只取版本字段，布局与 Windows SDK 一致）。
    #[repr(C)]
    struct VsFixedFileInfo {
        dw_signature: u32,
        dw_struc_version: u32,
        dw_file_version_ms: u32,
        dw_file_version_ls: u32,
        dw_product_version_ms: u32,
        dw_product_version_ls: u32,
        dw_file_flags_mask: u32,
        dw_file_flags: u32,
        dw_file_os: u32,
        dw_file_type: u32,
        dw_file_subtype: u32,
        dw_file_date_ms: u32,
        dw_file_date_ls: u32,
    }

    /// `VS_FFI_SIGNATURE`。
    const SIGNATURE: u32 = 0xFEEF_04BD;

    /// 读文件版本（`主.次.修订.构建`）。
    pub fn file_version(path: &Path) -> Option<String> {
        let wide: Vec<u16> = path
            .as_os_str()
            .encode_wide()
            .chain(std::iter::once(0))
            .collect();
        let mut handle: u32 = 0;
        let size = unsafe { GetFileVersionInfoSizeW(wide.as_ptr(), &mut handle) };
        if size == 0 {
            return None;
        }
        let mut buffer = vec![0u8; size as usize];
        let filled =
            unsafe { GetFileVersionInfoW(wide.as_ptr(), handle, size, buffer.as_mut_ptr()) };
        if filled == 0 {
            return None;
        }
        let root: Vec<u16> = "\\".encode_utf16().chain(std::iter::once(0)).collect();
        let mut info_ptr: *mut c_void = std::ptr::null_mut();
        let mut info_len: u32 = 0;
        let found = unsafe {
            VerQueryValueW(
                buffer.as_ptr() as *const c_void,
                root.as_ptr(),
                &mut info_ptr,
                &mut info_len,
            )
        };
        if found == 0 || info_ptr.is_null() {
            return None;
        }
        if info_len < std::mem::size_of::<VsFixedFileInfo>() as u32 {
            return None;
        }
        let info = unsafe { &*(info_ptr as *const VsFixedFileInfo) };
        if info.dw_signature != SIGNATURE {
            return None;
        }
        let ms = info.dw_file_version_ms;
        let ls = info.dw_file_version_ls;
        Some(format!(
            "{}.{}.{}.{}",
            (ms >> 16) & 0xFFFF,
            ms & 0xFFFF,
            (ls >> 16) & 0xFFFF,
            ls & 0xFFFF
        ))
    }
}

// ------------------------------------------------------------------ macOS

#[cfg(target_os = "macos")]
fn detect_impl() -> Option<DetectedApp> {
    let mut candidates = vec![PathBuf::from("/Applications").join(format!("{APP_NAME}.app"))];
    if let Some(home) = dirs::home_dir() {
        candidates.push(home.join("Applications").join(format!("{APP_NAME}.app")));
    }
    for bundle in candidates {
        if !bundle.is_dir() {
            continue;
        }
        let exe = bundle.join("Contents").join("MacOS").join(APP_NAME);
        if !exe.is_file() {
            continue;
        }
        return Some(build(APP_NAME, exe, "path"));
    }
    None
}

/// 读 `Info.plist` 的 `CFBundleShortVersionString`。
#[cfg(target_os = "macos")]
fn read_version(exe: &Path) -> Option<String> {
    let bundle = exe.parent()?.parent()?.parent()?;
    let text = fs::read_to_string(bundle.join("Contents").join("Info.plist")).ok()?;
    plist_string_value(&text, "CFBundleShortVersionString")
}

/// 从 plist 文本里取某个 key 的字符串值（只认 `<string>`）。
#[cfg(target_os = "macos")]
fn plist_string_value(text: &str, key: &str) -> Option<String> {
    let tag = format!("<key>{key}</key>");
    let index = text.find(&tag)?;
    let rest = &text[index + tag.len()..];
    let start = rest.find("<string>")? + "<string>".len();
    let end = rest[start..].find("</string>")? + start;
    let value = rest[start..end].trim();
    if value.is_empty() {
        None
    } else {
        Some(value.to_string())
    }
}

// ------------------------------------------------------------------ Linux

#[cfg(target_os = "linux")]
fn detect_impl() -> Option<DetectedApp> {
    let mut candidates: Vec<PathBuf> = vec![
        PathBuf::from("/usr/share/formatname"),
        PathBuf::from("/opt/formatname"),
    ];
    if let Some(home) = dirs::home_dir() {
        candidates.push(home.join(".local").join("share").join("formatname"));
    }
    for dir in candidates {
        for exe_name in ["formatname", "FormatName"] {
            let exe = dir.join(exe_name);
            if exe.is_file() {
                return Some(build(APP_NAME, exe, "path"));
            }
        }
    }
    if let Some(appimage) = env::var_os("APPIMAGE").map(PathBuf::from) {
        if appimage.is_file() {
            return Some(build(APP_NAME, appimage, "env"));
        }
    }
    None
}

/// Linux 上没有可靠的版本来源，返回 `None`。
#[cfg(target_os = "linux")]
fn read_version(_exe: &Path) -> Option<String> {
    None
}

/// 其它平台不支持探测。
#[cfg(not(any(target_os = "windows", target_os = "macos", target_os = "linux")))]
fn detect_impl() -> Option<DetectedApp> {
    None
}

/// 其它平台读不到版本。
#[cfg(not(any(target_os = "windows", target_os = "macos", target_os = "linux")))]
fn read_version(_exe: &Path) -> Option<String> {
    None
}
