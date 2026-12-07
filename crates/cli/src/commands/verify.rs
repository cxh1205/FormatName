//! `fmn verify`：校验当前状态与磁盘是否一致。
//!
//! 查四件事：
//! - 前置数据齐不齐（花名册 / 关键词 / 格式 / 文件清单）；
//! - 映射指向的文件是否在清单里、清单里的文件是否都已映射；
//! - 自定义名是否合法（单段、不含路径分隔符）；
//! - 计划能否生成（目标名冲突、生成不出名字）与文件是否真的在磁盘上。
//!
//! 一致时退出码 0；发现问题时退出码 1（问题清单在输出里）。

use std::path::PathBuf;

use formatname_core::types::{ConflictPolicy, PlanProblemCode};
use formatname_core::workflow_rules;
use serde_json::{Value, json};

use crate::commands::plan::{build_plan, problem_code_str, problem_message};
use crate::context::{CmdResult, Context};

/// 一条校验问题。
struct Issue {
    code: &'static str,
    file_name: Option<String>,
    message: String,
}

impl Issue {
    fn new(code: &'static str, file_name: Option<String>, message: String) -> Self {
        Self {
            code,
            file_name,
            message,
        }
    }

    fn to_json(&self) -> Value {
        json!({
            "code": self.code,
            "fileName": self.file_name,
            "message": self.message,
        })
    }
}

/// 文件名是否是单段（不含路径分隔符、不是 `.` / `..`）。
fn is_safe_name(name: &str) -> bool {
    !name.is_empty() && name != "." && name != ".." && !name.contains('/') && !name.contains('\\')
}

/// `fmn verify`：校验当前状态与磁盘是否一致。
pub fn run(ctx: &mut Context) -> CmdResult {
    let state = ctx.state_or_empty();
    let mut issues: Vec<Issue> = Vec::new();

    // 前置数据。
    if !workflow_rules::has_roster(&state) {
        issues.push(Issue::new(
            "NO_ROSTER",
            None,
            ctx.message("block", "NO_ROSTER"),
        ));
    }
    if state.selected_keywords.is_empty() {
        issues.push(Issue::new(
            "NO_KEYWORD",
            None,
            ctx.message("block", "NO_KEYWORD"),
        ));
    }
    if !workflow_rules::has_format_field(&state) {
        issues.push(Issue::new(
            "NO_FORMAT_FIELD",
            None,
            ctx.message("block", "NO_FORMAT_FIELD"),
        ));
    }
    if state.file_source.entries.is_empty() {
        issues.push(Issue::new(
            "NO_FILES",
            None,
            ctx.message("block", "NO_FILES"),
        ));
    }

    let entries = &state.file_source.entries;

    // 映射指向清单外的文件。
    for mapping in &state.mappings {
        if !entries.iter().any(|name| name == &mapping.file_name) {
            issues.push(Issue::new(
                "MAPPING_NOT_IN_LIST",
                Some(mapping.file_name.clone()),
                "映射指向的文件不在文件清单里".to_string(),
            ));
        }
    }

    // 清单里还没被映射的文件。
    for entry in entries {
        if !state
            .mappings
            .iter()
            .any(|mapping| &mapping.file_name == entry)
        {
            issues.push(Issue::new(
                "UNMAPPED",
                Some(entry.clone()),
                ctx.message("problem", "UNMAPPED"),
            ));
        }
    }

    // 自定义名必须是单段。
    for mapping in &state.mappings {
        if let Some(name) = mapping
            .custom_name
            .as_ref()
            .filter(|name| !is_safe_name(name))
        {
            issues.push(Issue::new(
                "INVALID_NAME",
                Some(mapping.file_name.clone()),
                ctx.message_with("failure", "INVALID_NAME", &[("name", name.clone())]),
            ));
        }
    }

    // 计划本身的问题（冲突、生成不出名字）。
    let result = build_plan(&state, ConflictPolicy::Suffix);
    for problem in &result.problems {
        if problem.code == PlanProblemCode::Unmapped {
            // 未映射上面已经报过，不重复。
            continue;
        }
        let target = result
            .targets
            .iter()
            .find(|item| Some(&item.file_name) == problem.file_name.as_ref())
            .map(|item| item.raw_target.clone())
            .unwrap_or_default();
        issues.push(Issue::new(
            problem_code_str(problem.code),
            problem.file_name.clone(),
            problem_message(ctx, problem.code, &target),
        ));
    }

    // 磁盘上是否真的还有这些文件。
    if let Some(folder) = state.file_source.folder_path.as_ref() {
        let folder = PathBuf::from(folder);
        for entry in entries {
            if !is_safe_name(entry) {
                continue;
            }
            if !folder.join(entry).exists() {
                issues.push(Issue::new(
                    "FILE_MISSING",
                    Some(entry.clone()),
                    "文件在磁盘上不存在".to_string(),
                ));
            }
        }
    }

    let consistent = issues.is_empty();
    let data = json!({
        "consistent": consistent,
        "count": issues.len(),
        "problems": issues.iter().map(Issue::to_json).collect::<Vec<Value>>(),
        "mapped": state.mappings.len(),
        "total": entries.len(),
    });

    let text = if consistent {
        format!("校验通过：{} 个文件全部已映射", entries.len())
    } else {
        let mut lines = vec![format!("发现 {} 个问题：", issues.len())];
        for issue in &issues {
            match &issue.file_name {
                Some(name) => lines.push(format!("  {name}：{}", issue.message)),
                None => lines.push(format!("  {}", issue.message)),
            }
        }
        lines.join("\n")
    };

    ctx.print(data, || text);
    Ok(if consistent { 0 } else { 1 })
}
