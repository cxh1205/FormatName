//! 产物下载链接。
//!
//! 规则（AGENTS.md §6）：
//! - 产物命名的**唯一来源**是 `spec/release-assets.json`；这里用 `include_str!` 在编译期内联，
//!   运行时不依赖仓库路径，也不重复写死任何文件名；
//! - 下载链接形状：`https://github.com/cxh1205/FormatName/releases/download/v{version}/{file}`；
//! - 网页版链接取 spec 里的 `web.url`；
//! - 版本号取 `env!("CARGO_PKG_VERSION")`（与 `package.json.version` 同源）。
//!
//! 本模块只拼字符串，不联网。

use std::sync::OnceLock;

use serde::{Deserialize, Serialize};

use formatname_core::types::OSKind;

/// 产物清单（编译期内联；路径相对本文件 `crates/platform/src/`）。
const RELEASE_ASSETS_SPEC: &str = include_str!("../../../spec/release-assets.json");

/// GitHub 仓库（owner/name），用于拼下载链接与 Release 页面地址。
const REPO_SLUG: &str = "cxh1205/FormatName";

/// 平台层通用错误：只给码与说明，不给 UI 文案。
///
/// 定义在 `crate::error`，本模块与 `settings` 共用同一个枚举。
pub use crate::error::PlatformError;

/// 一个可下载的产物。
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ReleaseAsset {
    /// 产物 id（对应 spec 里的 `id`）。
    pub id: String,
    /// 产物类型：`desktop-installer` / `desktop-portable` / `cli` / `web`。
    pub kind: String,
    /// 目标三元组，例如 `windows-x86_64`。
    pub target: String,
    /// 实际文件名（`{version}` 已替换成具体版本）。
    pub file: String,
    /// 下载链接（网页版产物指向站点地址）。
    pub url: String,
}

/// spec 里的一条产物。
#[derive(Debug, Deserialize)]
struct AssetSpec {
    id: String,
    kind: String,
    target: String,
    platform: String,
    arch: String,
    file: String,
}

/// spec 里的网页版条目。
#[derive(Debug, Deserialize)]
struct WebSpec {
    id: String,
    kind: String,
    file: String,
    url: String,
}

/// 整份产物清单。
#[derive(Debug, Deserialize)]
struct ReleaseSpec {
    version: String,
    web: WebSpec,
    assets: Vec<AssetSpec>,
}

/// 解析一次，缓存结果。
static SPEC: OnceLock<Result<ReleaseSpec, PlatformError>> = OnceLock::new();

/// 取内联的产物清单。
fn spec() -> Result<&'static ReleaseSpec, PlatformError> {
    match SPEC.get_or_init(|| {
        serde_json::from_str(RELEASE_ASSETS_SPEC).map_err(|error| {
            PlatformError::InvalidInput(format!("spec/release-assets.json 解析失败：{error}"))
        })
    }) {
        Ok(spec) => Ok(spec),
        Err(error) => Err(error.clone()),
    }
}

#[cfg(target_os = "windows")]
const CURRENT_OS: Option<OSKind> = Some(OSKind::Windows);
#[cfg(target_os = "macos")]
const CURRENT_OS: Option<OSKind> = Some(OSKind::Macos);
#[cfg(target_os = "linux")]
const CURRENT_OS: Option<OSKind> = Some(OSKind::Linux);
#[cfg(not(any(target_os = "windows", target_os = "macos", target_os = "linux")))]
const CURRENT_OS: Option<OSKind> = None;

#[cfg(target_arch = "x86_64")]
const CURRENT_ARCH: &str = "x86_64";
#[cfg(target_arch = "aarch64")]
const CURRENT_ARCH: &str = "aarch64";
#[cfg(not(any(target_arch = "x86_64", target_arch = "aarch64")))]
const CURRENT_ARCH: &str = "unknown";

/// 当前应用版本（版本唯一来源：`CARGO_PKG_VERSION`）。
pub fn current_version() -> &'static str {
    env!("CARGO_PKG_VERSION")
}

/// 当前操作系统；不受支持的平台返回 `None`。
pub fn current_os() -> Option<OSKind> {
    CURRENT_OS
}

/// 当前架构（`x86_64` / `aarch64` / `unknown`）。
pub fn current_arch() -> &'static str {
    CURRENT_ARCH
}

/// spec 里记录的版本（诊断用：可与 [`current_version`] 对比）。
pub fn spec_version() -> Option<String> {
    spec().ok().map(|spec| spec.version.clone())
}

/// 按当前 OS / arch 过滤出可下载的产物。
///
/// 返回的每条产物：`file` 已把 `{version}` 替换成传入的版本，`url` 是可直接打开的下载链接。
pub fn release_assets(version: &str) -> Result<Vec<ReleaseAsset>, PlatformError> {
    let spec = spec()?;
    validate_version(version)?;
    let Some(os) = current_os() else {
        return Ok(Vec::new());
    };
    let arch = current_arch();
    Ok(spec
        .assets
        .iter()
        .filter(|asset| asset.platform == platform_name(os) && asset.arch == arch)
        .map(|asset| to_asset(asset, version))
        .collect())
}

/// 取当前平台对应的下载链接。
///
/// 取该平台在 spec 里排第一的产物（安装版优先）；找不到对应平台 / 架构时返回 `None`。
pub fn asset_url(version: &str, os: OSKind, arch: &str) -> Option<String> {
    let spec = spec().ok()?;
    validate_version(version).ok()?;
    spec.assets
        .iter()
        .find(|asset| asset.platform == platform_name(os) && asset.arch == arch)
        .map(|asset| download_url(version, &render(&asset.file, version)))
}

/// 按类型取产物（如 `desktop-installer` / `desktop-portable` / `cli`）。
///
/// 找不到对应产物时返回 [`PlatformError::NotFound`]。
pub fn release_asset(
    version: &str,
    os: OSKind,
    arch: &str,
    kind: &str,
) -> Result<ReleaseAsset, PlatformError> {
    let spec = spec()?;
    validate_version(version)?;
    spec.assets
        .iter()
        .find(|asset| {
            asset.platform == platform_name(os) && asset.arch == arch && asset.kind == kind
        })
        .map(|asset| to_asset(asset, version))
        .ok_or_else(|| {
            PlatformError::NotFound(format!(
                "没有 {kind} 产物（{}-{}）",
                platform_name(os),
                arch
            ))
        })
}

/// 按类型取下载链接。
pub fn asset_url_for_kind(version: &str, os: OSKind, arch: &str, kind: &str) -> Option<String> {
    release_asset(version, os, arch, kind)
        .ok()
        .map(|asset| asset.url)
}

/// Release 页面地址（找不到对应产物时的兜底）。
pub fn release_page_url() -> String {
    format!("https://github.com/{REPO_SLUG}/releases")
}

/// 网页版地址（取 spec 里的 `web.url`）。
pub fn web_url() -> Option<String> {
    spec().ok().map(|spec| spec.web.url.clone())
}

/// 网页版产物条目（`file` 已替换版本号，`url` 指向站点地址）。
pub fn web_asset(version: &str) -> Option<ReleaseAsset> {
    let spec = spec().ok()?;
    validate_version(version).ok()?;
    Some(ReleaseAsset {
        id: spec.web.id.clone(),
        kind: spec.web.kind.clone(),
        target: "web".to_string(),
        file: render(&spec.web.file, version),
        url: spec.web.url.clone(),
    })
}

/// 下载链接：`https://github.com/<repo>/releases/download/v{version}/{file}`。
fn download_url(version: &str, file: &str) -> String {
    format!("https://github.com/{REPO_SLUG}/releases/download/v{version}/{file}")
}

/// 把 spec 条目转成对外的产物。
fn to_asset(asset: &AssetSpec, version: &str) -> ReleaseAsset {
    let file = render(&asset.file, version);
    ReleaseAsset {
        id: asset.id.clone(),
        kind: asset.kind.clone(),
        target: asset.target.clone(),
        url: download_url(version, &file),
        file,
    }
}

/// 替换 `{version}` 占位符。
fn render(template: &str, version: &str) -> String {
    template.replace("{version}", version)
}

/// spec 里的平台名。
fn platform_name(os: OSKind) -> &'static str {
    match os {
        OSKind::Windows => "windows",
        OSKind::Macos => "macos",
        OSKind::Linux => "linux",
    }
}

/// 版本号必须是「安全」的字符串：不允许路径分隔符与空白，避免拼出越界的 URL。
fn validate_version(version: &str) -> Result<(), PlatformError> {
    if version.is_empty() {
        return Err(PlatformError::InvalidInput("版本号不能为空".to_string()));
    }
    if !version
        .chars()
        .all(|character| character.is_ascii_alphanumeric() || matches!(character, '.' | '-' | '+'))
    {
        return Err(PlatformError::InvalidInput(format!(
            "版本号不合法：{version}"
        )));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    const VERSION: &str = "3.1.1";

    #[test]
    fn current_version_comes_from_the_package() {
        assert_eq!(current_version(), env!("CARGO_PKG_VERSION"));
        assert!(!current_version().is_empty());
    }

    #[test]
    fn spec_parses_and_ids_are_unique() {
        let spec = spec().expect("spec parses");
        assert!(!spec.assets.is_empty());
        assert!(!spec.web.url.is_empty());
        let mut ids: Vec<&str> = spec.assets.iter().map(|asset| asset.id.as_str()).collect();
        ids.sort_unstable();
        let count = ids.len();
        ids.dedup();
        assert_eq!(count, ids.len(), "产物 id 必须唯一");
        assert!(spec_version().is_some());
    }

    #[test]
    fn assets_are_filtered_by_current_platform() {
        let assets = release_assets(VERSION).expect("读取产物");
        assert!(!assets.is_empty(), "当前平台必须有产物");
        let os = current_os().expect("当前平台受支持");
        let arch = current_arch();
        for asset in &assets {
            assert_eq!(asset.target, format!("{}-{}", platform_name(os), arch));
            assert!(!asset.file.contains("{version}"), "文件名必须已替换版本号");
            assert!(asset.file.contains(VERSION));
            assert!(
                asset.url.starts_with(&format!(
                    "https://github.com/{REPO_SLUG}/releases/download/v{VERSION}/"
                )),
                "下载链接形状不对：{}",
                asset.url
            );
            assert!(asset.url.ends_with(&asset.file));
        }
    }

    #[test]
    fn desktop_and_cli_assets_exist_for_the_current_platform() {
        let assets = release_assets(VERSION).expect("读取产物");
        let kinds: Vec<&str> = assets.iter().map(|asset| asset.kind.as_str()).collect();
        assert!(kinds.contains(&"desktop-installer"));
        assert!(kinds.contains(&"cli"));
    }

    #[test]
    fn asset_url_returns_a_link_for_a_known_platform() {
        let url = asset_url(VERSION, OSKind::Windows, "x86_64").expect("windows 产物");
        assert!(url.starts_with(&format!(
            "https://github.com/{REPO_SLUG}/releases/download/v{VERSION}/"
        )));
        assert!(url.contains("setup.exe"));
    }

    #[test]
    fn asset_url_is_none_for_an_unknown_arch() {
        assert!(asset_url(VERSION, OSKind::Windows, "mips64").is_none());
    }

    #[test]
    fn asset_by_kind_finds_installer_portable_and_cli() {
        let installer =
            release_asset(VERSION, OSKind::Windows, "x86_64", "desktop-installer").expect("安装版");
        assert!(installer.file.starts_with("FormatName_"));
        let portable =
            release_asset(VERSION, OSKind::Windows, "x86_64", "desktop-portable").expect("便携版");
        assert!(portable.file.contains("portable"));
        let cli = release_asset(VERSION, OSKind::Windows, "x86_64", "cli").expect("CLI");
        assert!(cli.file.starts_with("fmn-"));
        assert!(cli.url.ends_with(&cli.file));
    }

    #[test]
    fn missing_kind_reports_not_found() {
        let error = release_asset(VERSION, OSKind::Linux, "x86_64", "nope")
            .expect_err("不存在的类型必须报错");
        assert_eq!(error.code(), "NOT_FOUND");
    }

    #[test]
    fn invalid_version_is_rejected() {
        let error = release_assets("bad/version").expect_err("非法版本必须报错");
        assert_eq!(error.code(), "INVALID_INPUT");
        assert!(asset_url("bad/version", OSKind::Windows, "x86_64").is_none());
    }

    #[test]
    fn release_page_url_points_to_the_repository() {
        assert_eq!(
            release_page_url(),
            format!("https://github.com/{REPO_SLUG}/releases")
        );
    }

    #[test]
    fn web_url_comes_from_the_spec() {
        let url = web_url().expect("网页版地址");
        assert!(url.starts_with("https://"));
        let asset = web_asset(VERSION).expect("网页版产物");
        assert_eq!(asset.kind, "web");
        assert_eq!(asset.target, "web");
        assert_eq!(asset.url, url);
        assert!(asset.file.contains(VERSION));
    }
}
