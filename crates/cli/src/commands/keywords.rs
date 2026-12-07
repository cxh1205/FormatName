//! `fmn keywords`：查看或设置参与匹配的关键词列（第 2 步）。
//!
//! 列统计与推荐全部来自核心（`keywords::column_stats` 与
//! `keyword_policy::recommend_keywords`），CLI 只负责把**码**映射成文案、
//! 解析 `--policy`、写盘。
//!
//! 字段名沿用旧 CLI（`upgrade/baseline/cli-legacy-keywords.json`）：
//! `columns` / `recommended` / `skipped` / `reasonCode` 不改名；
//! `skipped` 的每一项带上 `reasonCode`（旧版直接给中文）。

use formatname_core::keyword_policy::{self, KeywordPolicyInput};
use formatname_core::keywords;
use formatname_core::types::Numbering;
use formatname_core::workflow_rules;
use serde_json::{Value, json};

use crate::commands::status::{
    cli_text, keyword_reason_code, roster_or_blocked, skip_reason_code, skip_text, step_prefix,
    usage_error,
};
use crate::context::{CliError, CmdResult, Context};
use crate::envelope::exit;
use crate::messages::Lang;

/// `fmn keywords`。
pub fn run(
    ctx: &mut Context,
    list: bool,
    suggest: bool,
    explain: bool,
    set: Option<&str>,
    policy: Option<&str>,
) -> CmdResult {
    let state = ctx.state_or_empty();
    let roster = roster_or_blocked(ctx, &state)?;
    let headers = roster.headers.clone();

    let policy_input = parse_policy(ctx, policy)?;
    let stats = keywords::column_stats(roster);
    let recommendation = keyword_policy::recommend_keywords(&stats, policy_input.as_ref());
    let reason_code = keyword_reason_code(&recommendation.reason_code);

    // `--set`：设置关键词并写盘（优先于查看类选项）。
    if let Some(raw) = set {
        let chosen = parse_keywords(ctx, raw, &headers)?;
        let next = workflow_rules::reset_after_keyword_change(&state, &chosen);
        let revision = ctx.save_state(&next)?;

        let data = json!({
            "keywords": chosen,
            "step": next.step,
            "revision": revision,
        });
        let lang = ctx.lang;
        let prefix = step_prefix(lang, next.step);
        let joined = chosen.join(", ");
        let human = move || match lang {
            Lang::En => format!("{prefix} keywords set: {joined}"),
            _ => format!("{prefix} 已设置关键词：{joined}"),
        };
        ctx.print(data, human);
        return Ok(exit::OK);
    }

    // `--suggest`：只输出推荐列名（逗号分隔）。
    if suggest {
        let names = recommendation.headers.join(",");
        let data = json!({
            "recommended": recommendation.headers,
            "reasonCode": reason_code,
        });
        let human = move || names;
        ctx.print(data, human);
        return Ok(exit::OK);
    }

    // `--explain`：逐列说明为什么推荐 / 跳过。
    if explain {
        let ranked = keyword_policy::rank_keyword_columns(&stats, policy_input.as_ref());
        let mut columns: Vec<Value> = Vec::new();
        let mut rows: Vec<String> = Vec::new();
        for column in &stats {
            let header = column.header.clone();
            let recommended = recommendation.headers.contains(&header);
            let skipped = ranked.skipped.iter().find(|item| item.header == header);
            let (code, reason) = if recommended {
                (None, cli_text(ctx.lang, "recommended").to_string())
            } else if let Some(item) = skipped {
                let code = skip_reason_code(&item.reason_code);
                let text = skip_text(ctx, &item.reason_code, &recommendation.policy);
                (Some(code), text)
            } else if ranked.duplicates.iter().any(|item| item.header == header) {
                (None, cli_text(ctx.lang, "duplicates").to_string())
            } else {
                (None, cli_text(ctx.lang, "not_selected").to_string())
            };
            columns.push(json!({
                "header": header,
                "recommended": recommended,
                "reasonCode": code,
                "reason": reason,
            }));
            rows.push(format!("  {header} · {reason}"));
        }

        let data = json!({
            "columns": columns,
            "recommended": recommendation.headers,
            "reasonCode": reason_code,
            "policy": recommendation.policy,
        });

        let lang = ctx.lang;
        let prefix = step_prefix(lang, state.step);
        let recommended = recommendation.headers.join(", ");
        let human = move || {
            let mut lines = vec![match lang {
                Lang::En => format!("{prefix} recommended: {recommended}"),
                _ => format!("{prefix} 推荐：{recommended}"),
            }];
            lines.push(match lang {
                Lang::En => "Columns:".to_string(),
                _ => "逐列说明：".to_string(),
            });
            lines.extend(rows);
            lines.join("\n")
        };
        ctx.print(data, human);
        return Ok(exit::OK);
    }

    // 默认 / `--list`：列统计 + 推荐。
    let _ = list;
    let data = json!({
        "columns": stats,
        "selected": state.selected_keywords,
        "recommended": recommendation.headers,
        "skipped": recommendation
            .skipped
            .iter()
            .map(|item| json!({ "header": item.header, "reasonCode": skip_reason_code(&item.reason_code) }))
            .collect::<Vec<_>>(),
        "reasonCode": reason_code,
        "reason": ctx.message("reason", &reason_code),
        "policy": recommendation.policy,
    });

    let lang = ctx.lang;
    let prefix = step_prefix(lang, state.step);
    let selected = state.selected_keywords.join(", ");
    let recommended = recommendation.headers.join(", ");
    let reason = ctx.message("reason", &reason_code);
    let skipped: Vec<String> = recommendation
        .skipped
        .iter()
        .map(|item| {
            format!(
                "{}（{}）",
                item.header,
                skip_text(ctx, &item.reason_code, &recommendation.policy)
            )
        })
        .collect();
    let rows: Vec<String> = stats
        .iter()
        .map(|column| {
            format!(
                "  {} · {} {} · {} {} · {} {}",
                column.header,
                non_empty_label(lang),
                column.non_empty,
                unique_label(lang),
                column.unique,
                duplicate_label(lang),
                column.duplicate_groups
            )
        })
        .collect();

    let human = move || {
        let shown_selected = if selected.is_empty() {
            cli_text(lang, "none").to_string()
        } else {
            selected.clone()
        };
        let shown_recommended = if recommended.is_empty() {
            cli_text(lang, "none").to_string()
        } else {
            recommended.clone()
        };
        let mut lines = vec![match lang {
            Lang::En => format!("{prefix} selected: {shown_selected}"),
            _ => format!("{prefix} 当前关键词：{shown_selected}"),
        }];
        lines.push(match lang {
            Lang::En => format!("Recommended: {shown_recommended}"),
            _ => format!("推荐：{shown_recommended}"),
        });
        lines.push(match lang {
            Lang::En => format!("Reason: {reason}"),
            _ => format!("原因：{reason}"),
        });
        if !skipped.is_empty() {
            lines.push(match lang {
                Lang::En => format!("Skipped: {}", skipped.join(", ")),
                _ => format!("跳过：{}", skipped.join("、")),
            });
        }
        lines.push(match lang {
            Lang::En => "Columns:".to_string(),
            _ => "列统计：".to_string(),
        });
        lines.extend(rows);
        lines.join("\n")
    };

    ctx.print(data, human);
    Ok(exit::OK)
}

/// `--set a,b`：解析列名并检查是否都在表头里。
fn parse_keywords(ctx: &Context, raw: &str, headers: &[String]) -> Result<Vec<String>, CliError> {
    let chosen: Vec<String> = raw
        .split([',', '，'])
        .map(|item| item.trim().to_string())
        .filter(|item| !item.is_empty())
        .collect();
    if chosen.is_empty() {
        return Err(usage_error(
            ctx,
            match ctx.lang {
                Lang::En => "--set expects at least one column name".to_string(),
                _ => "--set 需要至少一个列名".to_string(),
            },
        ));
    }
    let unknown: Vec<String> = chosen
        .iter()
        .filter(|item| !headers.contains(item))
        .cloned()
        .collect();
    if !unknown.is_empty() {
        return Err(usage_error(
            ctx,
            match ctx.lang {
                Lang::En => format!(
                    "unknown column(s): {} (available: {})",
                    unknown.join(", "),
                    headers.join(", ")
                ),
                _ => format!(
                    "关键词不在表头中：{}（可用：{}）",
                    unknown.join("、"),
                    headers.join("、")
                ),
            },
        ));
    }
    Ok(chosen)
}

/// `--policy k=v,...`：覆盖推荐策略。
fn parse_policy(ctx: &Context, raw: Option<&str>) -> Result<Option<KeywordPolicyInput>, CliError> {
    let Some(raw) = raw else {
        return Ok(None);
    };
    let mut input = KeywordPolicyInput::default();
    for part in raw.split(',') {
        let part = part.trim();
        if part.is_empty() {
            continue;
        }
        let Some((key, value)) = part.split_once('=') else {
            return Err(usage_error(
                ctx,
                match ctx.lang {
                    Lang::En => format!("--policy expects key=value pairs: {part}"),
                    _ => format!("--policy 需要「键=值」格式：{part}"),
                },
            ));
        };
        let key = key.trim();
        let value = value.trim();
        match key {
            "shortNumericDigits" => input.short_numeric_digits = Some(parse_number(ctx, value)?),
            "longTextLimit" => input.long_text_limit = Some(parse_number(ctx, value)?),
            "maxColumns" => input.max_columns = Some(parse_number(ctx, value)?),
            "includeDuplicateColumns" => {
                input.include_duplicate_columns = Some(parse_bool(ctx, value)?)
            }
            "numbering" => {
                input.numbering = Some(match value {
                    "priority" => Numbering::Priority,
                    "quality" => Numbering::Quality,
                    other => {
                        return Err(usage_error(
                            ctx,
                            match ctx.lang {
                                Lang::En => {
                                    format!(
                                        "--policy numbering expects priority or quality: {other}"
                                    )
                                }
                                _ => format!(
                                    "--policy numbering 只能是 priority 或 quality：{other}"
                                ),
                            },
                        ));
                    }
                })
            }
            other => {
                return Err(usage_error(
                    ctx,
                    match ctx.lang {
                        Lang::En => format!("unknown policy key: {other}"),
                        _ => format!("未知的策略键：{other}"),
                    },
                ));
            }
        }
    }
    Ok(Some(input))
}

/// 策略里的数字。
fn parse_number(ctx: &Context, value: &str) -> Result<f64, CliError> {
    value.parse::<f64>().map_err(|_| {
        usage_error(
            ctx,
            match ctx.lang {
                Lang::En => format!("expected a number: {value}"),
                _ => format!("需要数字：{value}"),
            },
        )
    })
}

/// 策略里的布尔。
fn parse_bool(ctx: &Context, value: &str) -> Result<bool, CliError> {
    match value.to_ascii_lowercase().as_str() {
        "true" | "1" | "yes" | "on" => Ok(true),
        "false" | "0" | "no" | "off" => Ok(false),
        _ => Err(usage_error(
            ctx,
            match ctx.lang {
                Lang::En => format!("expected true or false: {value}"),
                _ => format!("需要 true 或 false：{value}"),
            },
        )),
    }
}

fn non_empty_label(lang: Lang) -> &'static str {
    match lang {
        Lang::En => "non-empty",
        _ => "非空",
    }
}

fn unique_label(lang: Lang) -> &'static str {
    match lang {
        Lang::En => "unique",
        _ => "唯一",
    }
}

fn duplicate_label(lang: Lang) -> &'static str {
    match lang {
        Lang::En => "duplicate groups",
        _ => "重复组",
    }
}
