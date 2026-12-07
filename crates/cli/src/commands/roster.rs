//! `fmn roster <文件>`：导入花名册（第 1 步）。
//!
//! 分派完全按核心的 `roster_file_kind`：
//! - `.xlsx` / `.xls` / `.xlsm` → `formatname_core::xlsx::roster_from_workbook_bytes`；
//! - `.csv` / `.tsv` → `parse_delimited_text` + `table_to_roster`；
//! - `.txt` 不是花名册来源（核心明确不支持）。
//!
//! 导入成功后按 `reset_after_roster_change` 重置派生状态（第 2–6 步），文件清单保留。

use std::fs;
use std::io::Read;
use std::path::Path;

use formatname_core::roster::{self, RosterFileKind};
use formatname_core::types::RosterData;
use formatname_core::workflow_rules;
use formatname_core::xlsx::{self, SheetSelector, WorkbookError};
use serde_json::json;

use crate::commands::status::{cli_error, step_prefix, usage_error};
use crate::context::{CliError, CmdResult, Context};
use crate::envelope::exit;
use crate::messages::Lang;

/// `fmn roster <文件>`。
pub fn run(
    ctx: &mut Context,
    file: Option<&str>,
    sheet: Option<&str>,
    delimiter: Option<&str>,
    no_header: bool,
) -> CmdResult {
    let Some(file) = file else {
        return Err(usage_error(ctx, usage_hint(ctx)));
    };

    let delimiter = parse_delimiter(ctx, delimiter)?;
    let (bytes, name) = read_bytes(ctx, file)?;
    let kind = detect_kind(ctx, &bytes, &name)?;
    let has_header = !no_header;

    let roster = match kind {
        RosterFileKind::Xlsx => {
            let selector = sheet.map(sheet_selector);
            match xlsx::roster_from_workbook_bytes(&bytes, has_header, selector.as_ref()) {
                Ok(Some(roster)) => roster,
                Ok(None) => {
                    return Err(cli_error(
                        ctx,
                        "PARSE_FAILED",
                        match ctx.lang {
                            Lang::En => "the workbook has no data rows".to_string(),
                            _ => "工作簿里没有数据行".to_string(),
                        },
                    ));
                }
                Err(WorkbookError::ParseFailed) => {
                    return Err(cli_error(
                        ctx,
                        "PARSE_FAILED",
                        match ctx.lang {
                            Lang::En => format!("cannot parse the workbook: {file}"),
                            _ => format!("无法解析工作簿：{file}"),
                        },
                    ));
                }
                Err(WorkbookError::SheetNotFound) => {
                    return Err(usage_error(
                        ctx,
                        match ctx.lang {
                            Lang::En => format!("no such worksheet: {}", sheet.unwrap_or_default()),
                            _ => format!("找不到工作表：{}", sheet.unwrap_or_default()),
                        },
                    ));
                }
            }
        }
        RosterFileKind::Text => {
            let text = String::from_utf8_lossy(&bytes);
            let delimiter = delimiter.unwrap_or_else(|| roster::detect_delimiter(&text));
            let matrix = roster::parse_delimited_text(&text, delimiter);
            match roster::table_to_roster(matrix, has_header, roster::roster_source_of(&name)) {
                Some(roster) => roster,
                None => {
                    return Err(cli_error(
                        ctx,
                        "PARSE_FAILED",
                        match ctx.lang {
                            Lang::En => "no table data found; check the file content".to_string(),
                            _ => "没有解析到表格数据，请检查文件内容".to_string(),
                        },
                    ));
                }
            }
        }
    };

    import(ctx, roster)
}

/// 导入并写盘。
fn import(ctx: &mut Context, roster: RosterData) -> CmdResult {
    let state = ctx.state_or_empty();
    // 指纹相同 → `None`：不是失败，只是内容没变。
    let next = workflow_rules::reset_after_roster_change(&state, &roster).unwrap_or_else(|| {
        let mut same = state.clone();
        same.roster = Some(roster.clone());
        same.roster_fingerprint = formatname_core::fingerprint::roster_fingerprint(&roster);
        same
    });
    let revision = ctx.save_state(&next)?;

    let data = json!({
        "headers": roster.headers,
        "rows": roster.rows.len(),
        "source": roster.source,
        "fingerprint": next.roster_fingerprint,
        "step": next.step,
        "revision": revision,
    });

    let lang = ctx.lang;
    let rows = roster.rows.len();
    let columns = roster.headers.len();
    let step = next.step;
    let prefix = step_prefix(lang, step);
    let human = move || match lang {
        Lang::En => format!("{prefix} imported roster: {rows} rows x {columns} columns"),
        _ => format!("{prefix} 已导入花名册：{rows} 行 × {columns} 列"),
    };

    ctx.print(data, human);
    Ok(exit::OK)
}

/// 用法提示。
fn usage_hint(ctx: &Context) -> String {
    match ctx.lang {
        Lang::En => {
            "usage: fmn roster <file.xlsx|csv> [--sheet <name|index>] [--delimiter <char>] [--no-header]"
                .to_string()
        }
        _ => "用法：fmn roster <文件.xlsx|csv> [--sheet <名称|序号>] [--delimiter <字符>] [--no-header]"
            .to_string(),
    }
}

/// 读文件（`-` 表示标准输入）。
fn read_bytes(ctx: &Context, file: &str) -> Result<(Vec<u8>, String), CliError> {
    if file == "-" {
        let mut buffer = Vec::new();
        std::io::stdin()
            .read_to_end(&mut buffer)
            .map_err(|error| cli_error(ctx, "IO", format!("读取标准输入失败：{error}")))?;
        return Ok((buffer, "-".to_string()));
    }
    let path = Path::new(file);
    if !path.exists() {
        return Err(cli_error(
            ctx,
            "NOT_FOUND",
            match ctx.lang {
                Lang::En => format!("roster file not found: {file}"),
                _ => format!("找不到花名册文件：{file}"),
            },
        ));
    }
    let bytes =
        fs::read(path).map_err(|error| cli_error(ctx, "IO", format!("读取花名册失败：{error}")))?;
    Ok((bytes, file.to_string()))
}

/// 按扩展名分派解析器（核心规则，不在这里另写一套）。
fn detect_kind(ctx: &Context, bytes: &[u8], name: &str) -> Result<RosterFileKind, CliError> {
    if name == "-" {
        // 标准输入没有文件名：按内容嗅探（xlsx 是 zip，头两个字节是 `PK`）。
        return Ok(if bytes.starts_with(b"PK") {
            RosterFileKind::Xlsx
        } else {
            RosterFileKind::Text
        });
    }
    roster::roster_file_kind(name, "").ok_or_else(|| {
        usage_error(
            ctx,
            match ctx.lang {
                Lang::En => {
                    "unsupported file type: a roster must be a spreadsheet (.xlsx / .xls / .xlsm / .csv / .tsv)"
                        .to_string()
                }
                _ => "不支持的文件类型：花名册必须是表格（.xlsx / .xls / .xlsm / .csv / .tsv）".to_string(),
            },
        )
    })
}

/// `--sheet`：名称或 1 起始的序号。
fn sheet_selector(sheet: &str) -> SheetSelector {
    let trimmed = sheet.trim();
    match trimmed.parse::<usize>() {
        Ok(index) => SheetSelector::Index(index),
        Err(_) => SheetSelector::Name(trimmed.to_string()),
    }
}

/// `--delimiter`：单个字符。
fn parse_delimiter(ctx: &Context, raw: Option<&str>) -> Result<Option<char>, CliError> {
    let Some(raw) = raw else {
        return Ok(None);
    };
    let mut chars = raw.chars();
    match (chars.next(), chars.next()) {
        (Some(ch), None) => Ok(Some(ch)),
        _ => Err(usage_error(
            ctx,
            match ctx.lang {
                Lang::En => "--delimiter expects a single character".to_string(),
                _ => "--delimiter 需要单个字符".to_string(),
            },
        )),
    }
}
