//! `fmn format`：查看或设置命名格式（第 3 步）。
//!
//! 预设与模板解析都在 CLI 层（这里只是「把用户说出的格式」翻译成
//! `FormatSegment`），名字怎么拼、怎么清洗由核心 `formatname_core::naming` 负责。
//!
//! 字段名沿用旧 CLI：`format` / `fields` / `presets` / `current` 不改名。

use std::collections::HashSet;

use formatname_core::types::{FormatSegment, RosterData, SegmentKind, WorkflowState};
use formatname_core::workflow_rules;
use formatname_core::{keyword_policy, keywords};
use serde_json::json;

use crate::commands::status::{
    blocked_error, format_label, roster_or_blocked, step_prefix, usage_error,
};
use crate::context::{CliError, CmdResult, Context};
use crate::envelope::exit;
use crate::messages::Lang;

/// 一个预设（三语）。
struct Preset {
    /// 预设 id（`--preset` 的取值）。
    id: &'static str,
    /// 名称与说明：简体中文、繁体中文、英文。
    labels: [(&'static str, &'static str); 3],
}

impl Preset {
    /// 按语言取名称与说明。
    fn text(&self, lang: Lang) -> (&'static str, &'static str) {
        let index = match lang {
            Lang::ZhCn => 0,
            Lang::ZhTw => 1,
            Lang::En => 2,
        };
        self.labels[index]
    }
}

/// 全部预设。
const PRESETS: [Preset; 5] = [
    Preset {
        id: "all",
        labels: [
            ("全部关键词", "按勾选顺序用下划线连接全部关键词（默认）"),
            ("全部關鍵詞", "依勾選順序用底線連接全部關鍵詞（預設）"),
            (
                "All keywords",
                "Joins every selected keyword with an underscore (default)",
            ),
        ],
    },
    Preset {
        id: "name_id",
        labels: [
            ("姓名_号码", "姓名类列在前，号码类列在后，下划线连接"),
            ("姓名_號碼", "姓名類欄在前，號碼類欄在後，底線連接"),
            (
                "Name_ID",
                "Name columns first, then ID columns, joined with underscores",
            ),
        ],
    },
    Preset {
        id: "id_name",
        labels: [
            ("号码_姓名", "号码类列在前，姓名类列在后，下划线连接"),
            ("號碼_姓名", "號碼類欄在前，姓名類欄在後，底線連接"),
            (
                "ID_Name",
                "ID columns first, then name columns, joined with underscores",
            ),
        ],
    },
    Preset {
        id: "name",
        labels: [
            ("仅姓名", "只取姓名类列"),
            ("僅姓名", "只取姓名類欄"),
            ("Name only", "Uses the name columns only"),
        ],
    },
    Preset {
        id: "id",
        labels: [
            ("仅号码", "只取号码类列"),
            ("僅號碼", "只取號碼類欄"),
            ("ID only", "Uses the ID columns only"),
        ],
    },
];

/// `fmn format`。
pub fn run(ctx: &mut Context, list: bool, preset: Option<&str>, custom: Option<&str>) -> CmdResult {
    let state = ctx.state_or_empty();

    // `--list` 不需要花名册：先列预设。
    if list {
        return list_presets(ctx, &state);
    }

    let roster = roster_or_blocked(ctx, &state)?;

    if let Some(preset_id) = preset {
        let segments = build_preset(ctx, &state, roster, preset_id)?;
        return apply(ctx, &state, segments);
    }

    if let Some(template) = custom {
        let segments = parse_template(ctx, template, &roster.headers)?;
        return apply(ctx, &state, segments);
    }

    // 默认：打印当前格式。
    let data = json!({
        "format": format_label(ctx.lang, &state.format_segments),
        "segments": state.format_segments,
        "fields": roster.headers,
        "step": state.step,
    });

    let lang = ctx.lang;
    let prefix = step_prefix(lang, state.step);
    let current = format_label(lang, &state.format_segments);
    let fields = roster.headers.join("、");
    let human = move || {
        let mut lines = vec![match lang {
            Lang::En => format!("{prefix} current format: {current}"),
            _ => format!("{prefix} 当前格式：{current}"),
        }];
        lines.push(match lang {
            Lang::En => format!("Available fields: {fields}"),
            _ => format!("可用字段：{fields}"),
        });
        lines.join("\n")
    };

    ctx.print(data, human);
    Ok(exit::OK)
}

/// `--list`：列出预设。
fn list_presets(ctx: &mut Context, state: &WorkflowState) -> CmdResult {
    let presets: Vec<serde_json::Value> = PRESETS
        .iter()
        .map(|preset| {
            let (name, description) = preset.text(ctx.lang);
            json!({ "id": preset.id, "name": name, "description": description })
        })
        .collect();
    let fields = state
        .roster
        .as_ref()
        .map(|roster| roster.headers.clone())
        .unwrap_or_default();
    let data = json!({
        "presets": presets,
        "fields": fields,
        "current": format_label(ctx.lang, &state.format_segments),
    });

    let lang = ctx.lang;
    let current = format_label(lang, &state.format_segments);
    let rows: Vec<String> = PRESETS
        .iter()
        .map(|preset| {
            let (name, description) = preset.text(lang);
            format!("  {}  {name} —— {description}", preset.id)
        })
        .collect();
    let fields = state
        .roster
        .as_ref()
        .map(|roster| roster.headers.join("、"))
        .unwrap_or_default();

    let human = move || {
        let mut lines = vec![match lang {
            Lang::En => format!("Current format: {current}"),
            _ => format!("当前格式：{current}"),
        }];
        lines.push(match lang {
            Lang::En => "Presets:".to_string(),
            _ => "预设：".to_string(),
        });
        lines.extend(rows);
        lines.push(match lang {
            Lang::En => format!("Available fields: {fields}"),
            _ => format!("可用字段：{fields}"),
        });
        lines.join("\n")
    };

    ctx.print(data, human);
    Ok(exit::OK)
}

/// 应用格式并写盘。
fn apply(ctx: &mut Context, state: &WorkflowState, segments: Vec<FormatSegment>) -> CmdResult {
    let next = workflow_rules::reset_after_format_change(state, &segments);
    let revision = ctx.save_state(&next)?;

    let data = json!({
        "format": format_label(ctx.lang, &segments),
        "segments": segments,
        "step": next.step,
        "revision": revision,
    });

    let lang = ctx.lang;
    let prefix = step_prefix(lang, next.step);
    let current = format_label(lang, &segments);
    let human = move || match lang {
        Lang::En => format!("{prefix} format set: {current}"),
        _ => format!("{prefix} 已设置格式：{current}"),
    };

    ctx.print(data, human);
    Ok(exit::OK)
}

/// 按预设构建格式段。
fn build_preset(
    ctx: &Context,
    state: &WorkflowState,
    roster: &RosterData,
    preset_id: &str,
) -> Result<Vec<FormatSegment>, CliError> {
    let fields: Vec<String> = match preset_id {
        "all" => selected_keywords(state, roster),
        "name_id" => {
            let (name, id) = classify(state, roster);
            let mut fields = name;
            fields.extend(id);
            fields
        }
        "id_name" => {
            let (name, id) = classify(state, roster);
            let mut fields = id;
            fields.extend(name);
            fields
        }
        "name" => classify(state, roster).0,
        "id" => classify(state, roster).1,
        other => {
            return Err(usage_error(
                ctx,
                match ctx.lang {
                    Lang::En => format!(
                        "unknown preset: {other} (available: all / name_id / id_name / name / id)"
                    ),
                    _ => format!("未知预设：{other}（可用：all / name_id / id_name / name / id）"),
                },
            ));
        }
    };

    if fields.is_empty() {
        return Err(blocked_error(
            ctx,
            "NO_KEYWORD",
            match ctx.lang {
                Lang::En => {
                    format!("preset \"{preset_id}\" finds no usable field in the selected keywords")
                }
                _ => format!("预设「{preset_id}」在当前关键词里找不到可用的字段"),
            },
        ));
    }
    Ok(join_fields(&fields))
}

/// 当前已选关键词里仍在表头中的列。
fn selected_keywords(state: &WorkflowState, roster: &RosterData) -> Vec<String> {
    state
        .selected_keywords
        .iter()
        .filter(|keyword| roster.headers.contains(*keyword))
        .cloned()
        .collect()
}

/// 把已选关键词分成「姓名类」与「号码类」（分类规则来自核心）。
fn classify(state: &WorkflowState, roster: &RosterData) -> (Vec<String>, Vec<String>) {
    let stats = keywords::column_stats(roster);
    let ranked = keyword_policy::rank_keyword_columns(&stats, None);
    let names: HashSet<&str> = ranked
        .name
        .iter()
        .map(|item| item.header.as_str())
        .collect();
    let ids: HashSet<&str> = ranked.id.iter().map(|item| item.header.as_str()).collect();
    let selected = selected_keywords(state, roster);
    let name = selected
        .iter()
        .filter(|keyword| names.contains(keyword.as_str()))
        .cloned()
        .collect();
    let id = selected
        .iter()
        .filter(|keyword| ids.contains(keyword.as_str()))
        .cloned()
        .collect();
    (name, id)
}

/// 用下划线连接一组字段。
fn join_fields(fields: &[String]) -> Vec<FormatSegment> {
    let mut segments: Vec<FormatSegment> = Vec::new();
    for field in fields {
        if !segments.is_empty() {
            segments.push(separator_segment(segments.len(), "_"));
        }
        segments.push(field_segment(segments.len(), field));
    }
    segments
}

/// 解析「{姓名}-{学号}」这样的模板：`{字段}` 是字段，其余原样当分隔符。
fn parse_template(
    ctx: &Context,
    template: &str,
    headers: &[String],
) -> Result<Vec<FormatSegment>, CliError> {
    let text = template.trim();
    if text.is_empty() {
        return Err(usage_error(
            ctx,
            match ctx.lang {
                Lang::En => "the format template must not be empty".to_string(),
                _ => "格式模板不能为空".to_string(),
            },
        ));
    }

    let mut segments: Vec<FormatSegment> = Vec::new();
    let mut rest = text;
    while !rest.is_empty() {
        if let Some(stripped) = rest.strip_prefix('{') {
            let Some(end) = stripped.find('}') else {
                return Err(usage_error(
                    ctx,
                    match ctx.lang {
                        Lang::En => "unbalanced braces in the format template".to_string(),
                        _ => "格式模板里的花括号没有配对".to_string(),
                    },
                ));
            };
            let field = stripped[..end].trim();
            if field.is_empty() {
                return Err(usage_error(
                    ctx,
                    match ctx.lang {
                        Lang::En => "the format template has an empty field name".to_string(),
                        _ => "格式模板里出现了空的字段名".to_string(),
                    },
                ));
            }
            if !headers.iter().any(|header| header == field) {
                return Err(usage_error(
                    ctx,
                    match ctx.lang {
                        Lang::En => format!(
                            "field \"{field}\" is not a roster header (available: {})",
                            headers.join(", ")
                        ),
                        _ => format!(
                            "模板里的字段「{field}」不在花名册表头中（可用字段：{}）",
                            headers.join("、")
                        ),
                    },
                ));
            }
            segments.push(field_segment(segments.len(), field));
            rest = &stripped[end + 1..];
        } else {
            let end = rest.find('{').unwrap_or(rest.len());
            let separator = &rest[..end];
            if !separator.is_empty() {
                segments.push(separator_segment(segments.len(), separator));
            }
            rest = &rest[end..];
        }
    }

    if !segments
        .iter()
        .any(|segment| segment.kind == SegmentKind::Field)
    {
        return Err(usage_error(
            ctx,
            match ctx.lang {
                Lang::En => "the format template needs at least one {field}".to_string(),
                _ => "格式模板里至少需要一个 {字段}".to_string(),
            },
        ));
    }
    Ok(segments)
}

/// 字段段（id 确定性生成，便于脚本比对）。
fn field_segment(index: usize, value: &str) -> FormatSegment {
    FormatSegment {
        id: format!("field-{index}"),
        kind: SegmentKind::Field,
        value: value.to_string(),
    }
}

/// 分隔符段（id 确定性生成）。
fn separator_segment(index: usize, value: &str) -> FormatSegment {
    FormatSegment {
        id: format!("sep-{index}"),
        kind: SegmentKind::Separator,
        value: value.to_string(),
    }
}
