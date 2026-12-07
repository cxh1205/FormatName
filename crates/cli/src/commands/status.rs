//! `fmn status`：进度摘要、阻塞**码**、下一步建议、状态来源与安装版信息。
//!
//! 硬约束（AGENTS.md §1.8）：
//! - 核心只返回码（`BlockReason` / `KeywordReasonCode` / `KeywordSkipReasonCode`），
//!   文案一律用 `ctx.message(...)` 从 `spec/messages/*.json` 取，**不在这里拼文案**；
//! - 阻塞码取自 `formatname_core::workflow_rules::advance_block_reason`，不重新实现规则。

use formatname_core::types::{
    BlockReason, FormatSegment, KeywordReasonCode, KeywordSkipReasonCode, RosterData, WorkflowState,
};
use formatname_core::workflow_rules;
use formatname_core::{keyword_policy, keywords};
use serde_json::{Value, json};

use crate::context::{CliError, CmdResult, Context};
use crate::envelope::exit;
use crate::messages::Lang;

/// 六步的步骤名与一句话说明（三语）。
///
/// 步骤名以 `packages/core-ts/src/types.ts` 的 `STEPS` 为准；
/// Rust 侧没有同名常量（核心不产出文案），这里在 CLI 层维护一份三语表。
#[derive(Debug, Clone, Copy)]
pub(crate) struct StepMeta {
    /// 步骤名（进度前缀里用）。
    pub title: &'static str,
    /// 一句话说明。
    pub hint: &'static str,
}

const STEPS_ZH_CN: [StepMeta; 6] = [
    StepMeta {
        title: "传花名册",
        hint: "上传表格或粘贴花名册，确认表头",
    },
    StepMeta {
        title: "选关键词",
        hint: "查看列统计，按推荐策略勾选参与匹配的列",
    },
    StepMeta {
        title: "排新格式",
        hint: "拖拽编排命名格式，分隔符是独立元素",
    },
    StepMeta {
        title: "列文件名",
        hint: "确认要重命名的文件",
    },
    StepMeta {
        title: "对新旧名",
        hint: "把每个文件对应到学生，核对新旧名称",
    },
    StepMeta {
        title: "改文件名",
        hint: "执行重命名，或复制终端命令",
    },
];

const STEPS_ZH_TW: [StepMeta; 6] = [
    StepMeta {
        title: "傳花名冊",
        hint: "上傳表格或貼上花名冊，確認表頭",
    },
    StepMeta {
        title: "選關鍵詞",
        hint: "查看欄統計，依推薦策略勾選參與配對的欄",
    },
    StepMeta {
        title: "排新格式",
        hint: "拖曳編排命名格式，分隔符是獨立元素",
    },
    StepMeta {
        title: "列檔名",
        hint: "確認要重新命名的檔案",
    },
    StepMeta {
        title: "對新舊名",
        hint: "把每個檔案對應到學生，核對新舊名稱",
    },
    StepMeta {
        title: "改檔名",
        hint: "執行重新命名，或複製終端命令",
    },
];

const STEPS_EN: [StepMeta; 6] = [
    StepMeta {
        title: "Import roster",
        hint: "Upload a spreadsheet or paste a roster, then confirm the header row",
    },
    StepMeta {
        title: "Pick keywords",
        hint: "Review column stats and pick the columns used for matching",
    },
    StepMeta {
        title: "Arrange format",
        hint: "Arrange the naming format; separators are standalone elements",
    },
    StepMeta {
        title: "List files",
        hint: "Confirm the files to rename",
    },
    StepMeta {
        title: "Match rows",
        hint: "Match each file to a student and review the old and new names",
    },
    StepMeta {
        title: "Rename files",
        hint: "Run the rename, or copy the terminal commands",
    },
];

/// 取第 `index` 步的步骤名与说明；越界返回 `None`。
pub(crate) fn step_meta(lang: Lang, index: u8) -> Option<StepMeta> {
    let table = match lang {
        Lang::ZhCn => &STEPS_ZH_CN,
        Lang::ZhTw => &STEPS_ZH_TW,
        Lang::En => &STEPS_EN,
    };
    table.get(index.checked_sub(1)? as usize).copied()
}

/// `(n/6-步骤名)` 进度前缀。
pub(crate) fn step_prefix(lang: Lang, index: u8) -> String {
    let title = step_meta(lang, index)
        .map(|meta| meta.title)
        .unwrap_or_default();
    format!("({index}/6-{title})")
}

/// CLI 自有文案（三语）。
///
/// 核心返回的码一律走 `ctx.message(...)`；这里只放**核心没有给码**的 CLI 侧说明。
pub(crate) fn cli_text(lang: Lang, key: &str) -> &str {
    match (lang, key) {
        (Lang::ZhCn, "recommended") => "推荐参与匹配",
        (Lang::ZhTw, "recommended") => "推薦參與配對",
        (Lang::En, "recommended") => "Recommended for matching",

        (Lang::ZhCn, "duplicates") => "有重复值，默认不推荐",
        (Lang::ZhTw, "duplicates") => "有重複值，預設不推薦",
        (Lang::En, "duplicates") => "Has duplicate values, not recommended by default",

        (Lang::ZhCn, "not_selected") => "未选中",
        (Lang::ZhTw, "not_selected") => "未選中",
        (Lang::En, "not_selected") => "Not selected",

        (Lang::ZhCn, "empty_format") => "（空）",
        (Lang::ZhTw, "empty_format") => "（空）",
        (Lang::En, "empty_format") => "(empty)",

        (Lang::ZhCn, "ready") => "本步已就绪，可以继续。",
        (Lang::ZhTw, "ready") => "本步已就緒，可以繼續。",
        (Lang::En, "ready") => "This step is ready, you can continue.",

        (Lang::ZhCn, "none") => "（无）",
        (Lang::ZhTw, "none") => "（無）",
        (Lang::En, "none") => "(none)",

        (Lang::ZhCn, "path") => "路径",
        (Lang::ZhTw, "path") => "路徑",
        (Lang::En, "path") => "Path",

        (Lang::ZhCn, "version") => "版本",
        (Lang::ZhTw, "version") => "版本",
        (Lang::En, "version") => "Version",

        (Lang::ZhCn, "data_dir") => "数据目录",
        (Lang::ZhTw, "data_dir") => "資料目錄",
        (Lang::En, "data_dir") => "Data directory",

        (Lang::ZhCn, "state_file") => "状态文件",
        (Lang::ZhTw, "state_file") => "狀態檔案",
        (Lang::En, "state_file") => "State file",

        (Lang::ZhCn, "state_source") => "状态来源",
        (Lang::ZhTw, "state_source") => "狀態來源",
        (Lang::En, "state_source") => "State source",

        (Lang::ZhCn, "detect_source") => "探测来源",
        (Lang::ZhTw, "detect_source") => "偵測來源",
        (Lang::En, "detect_source") => "Detection source",

        (Lang::ZhCn, "lock_file") => "锁文件",
        (Lang::ZhTw, "lock_file") => "鎖定檔案",
        (Lang::En, "lock_file") => "Lock file",

        _ => key,
    }
}

/// 用法错误：码固定为 `USAGE`（退出码 2），说明放在 `hint` 里。
pub(crate) fn usage_error(ctx: &Context, hint: impl Into<String>) -> CliError {
    CliError::new("USAGE", ctx.message("error", "USAGE")).with_hint(hint)
}

/// 一般错误：文案走码表的 `error` 段，具体说明放在 `hint` 里。
pub(crate) fn cli_error(ctx: &Context, code: &str, hint: impl Into<String>) -> CliError {
    CliError::new(code, ctx.message("error", code)).with_hint(hint)
}

/// 需要花名册的命令（第 2、3 步）：没有花名册时给 `NO_ROSTER` 阻塞错误。
pub(crate) fn roster_or_blocked<'a>(
    ctx: &Context,
    state: &'a WorkflowState,
) -> Result<&'a RosterData, CliError> {
    match state.roster.as_ref() {
        Some(roster) if !roster.rows.is_empty() => Ok(roster),
        _ => Err(blocked_error(
            ctx,
            "NO_ROSTER",
            match ctx.lang {
                Lang::En => "fmn roster <file.xlsx|csv>".to_string(),
                _ => "fmn roster <文件.xlsx|csv>".to_string(),
            },
        )),
    }
}

/// 状态未就绪：码固定为 `BLOCKED`（退出码 3），文案走码表。
pub(crate) fn blocked_error(ctx: &Context, code: &str, hint: impl Into<String>) -> CliError {
    CliError::blocked(ctx.message("block", code), hint)
}

/// 核心枚举 → 稳定的**码**字符串。
///
/// 直接借用核心自己的 serde 改名规则（`SCREAMING_SNAKE_CASE`），不另写映射表。
pub(crate) fn code_of<T: serde::Serialize>(value: &T) -> String {
    serde_json::to_value(value)
        .ok()
        .and_then(|value| value.as_str().map(str::to_string))
        .unwrap_or_default()
}

/// 阻塞原因 → 码（`NO_ROSTER` / `NO_KEYWORD` / …）。
pub(crate) fn block_reason_code(reason: &BlockReason) -> String {
    code_of(reason)
}

/// 关键词推荐原因 → 码（`RECOMMENDED` / `FALLBACK_UNIQUE` / `NONE`）。
pub(crate) fn keyword_reason_code(reason: &KeywordReasonCode) -> String {
    code_of(reason)
}

/// 跳过原因 → 码（`SERIAL` / `SHORT_NUMERIC` / `DATE` / `LONG_TEXT` / `EMPTY`）。
pub(crate) fn skip_reason_code(reason: &KeywordSkipReasonCode) -> String {
    code_of(reason)
}

/// 跳过的列 → 码表文案（占位符按策略补齐）。
pub(crate) fn skip_text(
    ctx: &Context,
    reason: &KeywordSkipReasonCode,
    policy: &formatname_core::types::KeywordPolicy,
) -> String {
    let code = skip_reason_code(reason);
    match reason {
        KeywordSkipReasonCode::ShortNumeric => ctx.message_with(
            "skip",
            &code,
            &[("digits", policy.short_numeric_digits.to_string())],
        ),
        KeywordSkipReasonCode::LongText => ctx.message_with(
            "skip",
            &code,
            &[("limit", policy.long_text_limit.to_string())],
        ),
        _ => ctx.message("skip", &code),
    }
}

/// 当前格式的人类可读形式（字段包花括号，空格式显示「（空）」）。
pub(crate) fn format_label(lang: Lang, segments: &[FormatSegment]) -> String {
    if segments.is_empty() {
        return cli_text(lang, "empty_format").to_string();
    }
    segments
        .iter()
        .map(|segment| match segment.kind {
            formatname_core::types::SegmentKind::Field => format!("{{{}}}", segment.value),
            formatname_core::types::SegmentKind::Separator => segment.value.clone(),
        })
        .collect()
}

/// 下一步建议命令。
///
/// 有阻塞码时按**阻塞的那一步**给建议；没有阻塞时按「最远能走到的步骤」给建议
/// （那一步正是还缺数据的一步）。
pub(crate) fn next_command(lang: Lang, block: Option<&BlockReason>, step: u8) -> String {
    match block {
        Some(BlockReason::NoRoster) => roster_command(lang),
        Some(BlockReason::NoKeyword) => keywords_command(lang),
        Some(BlockReason::NoFormatField) => format_command(lang),
        Some(BlockReason::NoFiles) => files_command(lang),
        Some(BlockReason::UnmappedFiles) => "fmn map --auto".to_string(),
        None => match step {
            1 => roster_command(lang),
            2 => keywords_command(lang),
            3 => format_command(lang),
            4 => files_command(lang),
            5 => "fmn map --auto".to_string(),
            _ => "fmn run --dry-run".to_string(),
        },
    }
}

fn roster_command(lang: Lang) -> String {
    match lang {
        Lang::En => "fmn roster <file.xlsx|csv>".to_string(),
        _ => "fmn roster <文件.xlsx|csv>".to_string(),
    }
}

fn keywords_command(lang: Lang) -> String {
    match lang {
        Lang::En => "fmn keywords --set <column>[,<column>...]".to_string(),
        Lang::ZhTw => "fmn keywords --set <欄名>[,<欄名>...]".to_string(),
        Lang::ZhCn => "fmn keywords --set <列名>[,<列名>...]".to_string(),
    }
}

fn format_command(lang: Lang) -> String {
    match lang {
        Lang::En => "fmn format --custom \"{column}_{column}\"".to_string(),
        Lang::ZhTw => "fmn format --custom \"{欄位}_{欄位}\"".to_string(),
        Lang::ZhCn => "fmn format --custom \"{字段}_{字段}\"".to_string(),
    }
}

fn files_command(lang: Lang) -> String {
    match lang {
        Lang::En => "fmn files --folder <dir>".to_string(),
        Lang::ZhTw => "fmn files --folder <目錄>".to_string(),
        Lang::ZhCn => "fmn files --folder <目录>".to_string(),
    }
}

/// 花名册摘要（表头、行数、来源、前三行）。
pub(crate) fn roster_summary(roster: &Option<formatname_core::types::RosterData>) -> Option<Value> {
    roster.as_ref().map(|data| {
        json!({
            "headers": data.headers,
            "rows": data.rows.len(),
            "source": data.source,
            "preview": data.rows.iter().take(3).collect::<Vec<_>>(),
        })
    })
}

/// 关键词摘要（当前选择、推荐、跳过列与原因码）。
pub(crate) fn keyword_summary(state: &formatname_core::types::WorkflowState) -> Option<Value> {
    let roster = state.roster.as_ref()?;
    let stats = keywords::column_stats(roster);
    let recommendation = keyword_policy::recommend_keywords(&stats, None);
    Some(json!({
        "selected": state.selected_keywords,
        "recommended": recommendation.headers,
        "skipped": recommendation
            .skipped
            .iter()
            .map(|item| json!({ "header": item.header, "reasonCode": skip_reason_code(&item.reason_code) }))
            .collect::<Vec<_>>(),
        "reasonCode": keyword_reason_code(&recommendation.reason_code),
    }))
}

/// 安装版信息（探测不到时 `detected` 为 `false`，其余为 `null`）。
pub(crate) fn app_info() -> Value {
    match formatname_platform::discovery::detect_app() {
        Some(found) => json!({
            "detected": true,
            "name": found.name,
            "path": found.exe.to_string_lossy(),
            "version": found.version,
            "dataDir": found.data_dir.map(|path| path.to_string_lossy().to_string()),
            "source": found.source,
        }),
        None => json!({
            "detected": false,
            "name": Value::Null,
            "path": Value::Null,
            "version": Value::Null,
            "dataDir": Value::Null,
            "source": Value::Null,
        }),
    }
}

/// 安装版的人类可读一行。
pub(crate) fn app_line(ctx: &Context, app: &Value) -> String {
    let detected = app
        .get("detected")
        .and_then(Value::as_bool)
        .unwrap_or(false);
    if !detected {
        return match ctx.lang {
            Lang::En => "Desktop app: not detected".to_string(),
            _ => "桌面版：未检测到".to_string(),
        };
    }
    let name = app
        .get("name")
        .and_then(Value::as_str)
        .unwrap_or("FormatName");
    let version = app
        .get("version")
        .and_then(Value::as_str)
        .unwrap_or_default();
    let path = app.get("path").and_then(Value::as_str).unwrap_or_default();
    let source = app
        .get("source")
        .and_then(Value::as_str)
        .unwrap_or_default();
    match ctx.lang {
        Lang::En => format!("Desktop app: {name} {version} ({path}, source {source})"),
        _ => format!("桌面版：{name} {version}（{path}，来源 {source}）"),
    }
}

/// `fmn status`。
pub fn run(ctx: &mut Context) -> CmdResult {
    let state = ctx.state_or_empty();
    let step = workflow_rules::clamp_step_to_data(&state);
    let block_reason = workflow_rules::advance_block_reason(&state, step);
    let block_code = block_reason.as_ref().map(block_reason_code);
    let can_advance = step < 6 && block_reason.is_none();
    // 没有阻塞时，建议指向「最远能走到的那一步」——那一步正是还缺数据的一步。
    let suggestion_step = match block_reason {
        Some(_) => step,
        None => workflow_rules::furthest_reachable_step(&state),
    };
    let next = next_command(ctx.lang, block_reason.as_ref(), suggestion_step);

    let entries = &state.file_source.entries;
    let total = entries.len();
    let mapped = state.mappings.len();
    let pending = total.saturating_sub(mapped);

    let meta = step_meta(ctx.lang, step);
    let roster = roster_summary(&state.roster);
    let keywords = keyword_summary(&state);
    let format = format_label(ctx.lang, &state.format_segments);
    let app = app_info();

    let data = json!({
        "step": step,
        "stepTitle": meta.map(|item| item.title),
        "stepHint": meta.map(|item| item.hint),
        "blockReason": block_code,
        "canAdvance": can_advance,
        "nextCommand": next,
        "roster": roster,
        "keywords": keywords,
        "format": format,
        "files": {
            "count": total,
            "sample": entries.iter().take(10).collect::<Vec<_>>(),
        },
        "mappings": {
            "total": total,
            "mapped": mapped,
            "pending": pending,
        },
        "stateSource": ctx.meta.state_source,
        "dataDir": ctx.meta.data_dir,
        "stateFile": ctx.state_path.to_string_lossy(),
        "app": app,
    });

    // 人类可读文案：核心码一律先经码表映射，闭包里不再碰 ctx。
    let lang = ctx.lang;
    let block_text: Option<String> = block_code.as_ref().map(|code| match code.as_str() {
        "UNMAPPED_FILES" => ctx.message_with("block", code, &[("count", pending.to_string())]),
        _ => ctx.message("block", code),
    });
    let ready_text = cli_text(lang, "ready").to_string();
    let none_text = cli_text(lang, "none").to_string();
    let state_source = ctx.meta.state_source.clone();
    let data_dir = ctx.meta.data_dir.clone();
    let state_file = ctx.state_path.to_string_lossy().to_string();
    let roster_rows = state.roster.as_ref().map(|data| data.rows.len());
    let roster_columns = state.roster.as_ref().map(|data| data.headers.len());
    let selected = state.selected_keywords.join(", ");
    let app_line = app_line(ctx, &app);

    let human = move || {
        let mut lines = Vec::new();
        let prefix = step_prefix(lang, step);
        match &block_text {
            Some(text) => lines.push(format!("{prefix} {text}")),
            None => lines.push(format!("{prefix} {ready_text}")),
        }
        lines.push(match lang {
            Lang::En => format!("Next: {next}"),
            _ => format!("下一步：{next}"),
        });
        if let (Some(rows), Some(columns)) = (roster_rows, roster_columns) {
            lines.push(match lang {
                Lang::En => format!("Roster: {rows} rows x {columns} columns"),
                _ => format!("花名册：{rows} 行 × {columns} 列"),
            });
        }
        let shown_keywords = if selected.is_empty() {
            none_text.clone()
        } else {
            selected.clone()
        };
        lines.push(match lang {
            Lang::En => format!("Keywords: {shown_keywords}"),
            _ => format!("关键词：{shown_keywords}"),
        });
        lines.push(match lang {
            Lang::En => format!("Format: {format}"),
            _ => format!("格式：{format}"),
        });
        lines.push(match lang {
            Lang::En => format!("Files: {total}"),
            _ => format!("文件：{total} 个"),
        });
        lines.push(match lang {
            Lang::En => format!("Mapped: {mapped} / {total}"),
            _ => format!("映射：{mapped} / {total}"),
        });
        lines.push(match lang {
            Lang::En => format!("State source: {state_source}"),
            _ => format!("状态来源：{state_source}"),
        });
        lines.push(match lang {
            Lang::En => format!("Data dir: {data_dir}"),
            _ => format!("数据目录：{data_dir}"),
        });
        lines.push(match lang {
            Lang::En => format!("State file: {state_file}"),
            _ => format!("状态文件：{state_file}"),
        });
        lines.push(app_line);
        lines.join("\n")
    };

    ctx.print(data, human);
    Ok(exit::OK)
}
