//! 第 1 步：花名册解析与指纹。
//!
//! 规则全部来自 `formatname_core`：这里只做参数转换、base64 解码与文件类型分派。
//!
//! - 文件字节走 base64 过 IPC（上限 32 MB，超限 `INVALID_INPUT`）；
//! - 文件类型按 `roster_file_kind` 分派：工作簿 / 分隔文本；
//! - `.txt` 不是花名册来源（`roster_file_kind` 返回 `None` → `INVALID_INPUT`）。

use base64::Engine as _;
use base64::engine::general_purpose::STANDARD as BASE64;
use formatname_core::fingerprint::roster_fingerprint as core_fingerprint;
use formatname_core::roster::{
    RosterFileKind, roster_file_kind, roster_from_matrix, roster_from_text, roster_source_of,
};
use formatname_core::types::{RosterData, RosterSource};
use formatname_core::xlsx::{WorkbookError, roster_from_workbook_bytes};

use super::CommandError;

/// 花名册文件上限：32 MB（AGENTS.md §3）。
pub const MAX_ROSTER_BYTES: usize = 32 * 1024 * 1024;

/// 解析花名册文件（字节以 base64 传入）。
///
/// `has_header` 缺省按「首行是表头」处理。
#[tauri::command]
pub fn parse_roster_file(
    name: String,
    mime: String,
    bytes: String,
    has_header: Option<bool>,
) -> Result<Option<RosterData>, CommandError> {
    let decoded = BASE64.decode(bytes.as_bytes()).map_err(|error| {
        CommandError::new(
            "INVALID_INPUT",
            format!("花名册内容不是合法的 base64：{error}"),
        )
    })?;
    if decoded.len() > MAX_ROSTER_BYTES {
        return Err(CommandError::new(
            "INVALID_INPUT",
            format!(
                "花名册文件超过上限（{} MB）",
                MAX_ROSTER_BYTES / 1024 / 1024
            ),
        ));
    }

    let kind = roster_file_kind(&name, &mime)
        .ok_or_else(|| CommandError::new("INVALID_INPUT", format!("不支持的花名册文件：{name}")))?;
    let has_header = has_header.unwrap_or(true);

    match kind {
        RosterFileKind::Xlsx => {
            roster_from_workbook_bytes(&decoded, has_header, None).map_err(workbook_error)
        }
        RosterFileKind::Text => {
            // 文本按 UTF-8 解码；非法字节替换成 U+FFFD（与网页端 TextDecoder 一致）。
            let text = String::from_utf8_lossy(&decoded).into_owned();
            let source = roster_source_of(&name);
            Ok(roster_from_text(&text, None, has_header, source))
        }
    }
}

/// 解析分隔文本（CSV / TSV / 粘贴的纯文本）。
#[tauri::command]
pub fn parse_roster_text(
    text: String,
    delimiter: Option<String>,
    has_header: bool,
    file_name: Option<String>,
) -> Result<Option<RosterData>, CommandError> {
    // 分隔符是单个字符；空串按「自动探测」处理（spec §4.4）。
    let delimiter = match delimiter.as_deref() {
        Some(value) if !value.is_empty() => value.chars().next(),
        _ => None,
    };
    // 给出文件名时按扩展名决定来源；缺省是粘贴的纯文本。
    let source = match file_name.as_deref() {
        Some(name) => roster_source_of(name),
        None => RosterSource::ClipboardText,
    };
    Ok(roster_from_text(&text, delimiter, has_header, source))
}

/// 解析二维表（剪贴板 HTML 展平后的结果等）。
#[tauri::command]
pub fn parse_roster_table(
    matrix: Vec<Vec<String>>,
    has_header: bool,
    source: RosterSource,
) -> Result<Option<RosterData>, CommandError> {
    Ok(roster_from_matrix(matrix, has_header, source))
}

/// 花名册指纹：`<hex>:<行数>`，同一内容不同来源同指纹。
#[tauri::command]
pub fn roster_fingerprint(roster: RosterData) -> Result<String, CommandError> {
    Ok(core_fingerprint(&roster))
}

/// 工作簿解析失败 → 命令错误。
fn workbook_error(error: WorkbookError) -> CommandError {
    match error {
        WorkbookError::ParseFailed => CommandError::new("PARSE_FAILED", "工作簿无法解析"),
        WorkbookError::SheetNotFound => CommandError::new("INVALID_INPUT", "工作表不存在"),
    }
}
