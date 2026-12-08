//! `fmn skill` 与 `fmn completion`。
//!
//! skill 的内容在**编译期内联**（`include_str!`），所以 `fmn skill show` 与仓库里的
//! `skills/fmn/**` 永远是同一份，不会出现「文档改了、二进制没改」的漂移。
//!
//! `skill install` 复制**整个目录**（`SKILL.md` + `references/`）；目标已存在且内容不同
//! 时必须显式 `--force`。安装位置会记在数据目录的 `skill-installs.json` 里，
//! `fmn uninstall` 据此只删自己装过的东西。

use std::fs;
use std::path::{Path, PathBuf};

use serde_json::{Value, json};

use crate::args::SkillAction;
use crate::commands::plan::usage_error;
use crate::context::{CliError, CmdResult, Context};

/// 内嵌的 skill 原文与参考文档（编译期内联）。
const SKILL_MD: &str = include_str!("../../../../skills/fmn/SKILL.md");
const COMMANDS_MD: &str = include_str!("../../../../skills/fmn/references/commands.md");
const STATE_AND_CONFIG_MD: &str =
    include_str!("../../../../skills/fmn/references/state-and-config.md");
const TROUBLESHOOTING_MD: &str =
    include_str!("../../../../skills/fmn/references/troubleshooting.md");

/// 命令面的唯一来源（`spec/cli-commands.json`）。
const CLI_SPEC: &str = include_str!("../../../../spec/cli-commands.json");

/// 安装标记文件：写在被安装目录里，`uninstall` 据此确认「这是 fmn 装的」。
pub(crate) const MARKER_FILE: &str = ".fmn-install.json";

/// skill 的目录名（必须与 `skills/fmn/` 一致）。
const SKILL_DIR_NAME: &str = "fmn";

/// 一个内嵌文件。
struct EmbeddedFile {
    /// 相对 `skills/fmn/` 的路径。
    path: &'static str,
    /// 文件内容。
    content: &'static str,
}

/// 内嵌文件表。
const EMBEDDED: &[EmbeddedFile] = &[
    EmbeddedFile {
        path: "SKILL.md",
        content: SKILL_MD,
    },
    EmbeddedFile {
        path: "references/commands.md",
        content: COMMANDS_MD,
    },
    EmbeddedFile {
        path: "references/state-and-config.md",
        content: STATE_AND_CONFIG_MD,
    },
    EmbeddedFile {
        path: "references/troubleshooting.md",
        content: TROUBLESHOOTING_MD,
    },
];

/// frontmatter 里允许出现的顶层键。
const ALLOWED_KEYS: [&str; 5] = [
    "name",
    "description",
    "license",
    "metadata",
    "allowed-tools",
];

/// description 的长度上限。
const DESCRIPTION_LIMIT: usize = 1024;

/// 安装记录文件（数据目录下）。
pub(crate) fn install_record_path(data_dir: &Path) -> PathBuf {
    data_dir.join("skill-installs.json")
}

/// 读安装记录（返回已安装目录的路径列表）。
pub(crate) fn read_install_records(data_dir: &Path) -> Vec<String> {
    read_install_entries(data_dir)
        .iter()
        .filter_map(|item| item.get("path").and_then(Value::as_str))
        .map(str::to_string)
        .collect()
}

/// 读安装记录里的原始条目。
fn read_install_entries(data_dir: &Path) -> Vec<Value> {
    let path = install_record_path(data_dir);
    let Ok(text) = fs::read_to_string(path) else {
        return Vec::new();
    };
    let Ok(value) = serde_json::from_str::<Value>(&text) else {
        return Vec::new();
    };
    value
        .get("installs")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default()
}

/// 记一笔安装（失败不致命：只是之后 `uninstall` 找不到它）。
fn record_install(data_dir: &Path, target: &Path, agent: &str) -> bool {
    let path = install_record_path(data_dir);
    let target_text = target.to_string_lossy().to_string();
    let mut items: Vec<Value> = read_install_entries(data_dir)
        .into_iter()
        .filter(|item| item.get("path").and_then(Value::as_str) != Some(target_text.as_str()))
        .collect();
    items.push(json!({
        "path": target_text,
        "agent": agent,
        "version": env!("CARGO_PKG_VERSION"),
    }));
    let payload = json!({ "installs": items });
    let Ok(text) = serde_json::to_string_pretty(&payload) else {
        return false;
    };
    let parent = path.parent().unwrap_or_else(|| Path::new("."));
    if fs::create_dir_all(parent).is_err() {
        return false;
    }
    fs::write(&path, text).is_ok()
}
/// 用户主目录（不引入 `dirs` 依赖）。
fn home_dir() -> Option<PathBuf> {
    std::env::var_os("HOME")
        .or_else(|| std::env::var_os("USERPROFILE"))
        .map(PathBuf::from)
        .filter(|path| !path.as_os_str().is_empty())
}

/// 当前项目目录。
fn project_dir() -> Option<PathBuf> {
    std::env::current_dir().ok()
}

/// 目标安装目录。
///
/// - `--dest <dir>`：把这个目录当作 skills 根目录，skill 装在 `<dir>/fmn/`；
/// - `claude` → `~/.claude/skills/fmn/`（`--project` → `<项目>/.claude/skills/fmn/`）；
/// - `codex` → `~/.codex/skills/fmn/`（`--project` → `<项目>/.codex/skills/fmn/`）；
/// - `generic` → `<项目>/.agents/skills/fmn/`。
fn install_target(
    ctx: &Context,
    agent: &str,
    dest: Option<&Path>,
    project: bool,
) -> Result<PathBuf, CliError> {
    if let Some(dest) = dest {
        return Ok(dest.join(SKILL_DIR_NAME));
    }
    let agent = agent.trim().to_lowercase();
    match agent.as_str() {
        "claude" => {
            let base = if project { project_dir() } else { home_dir() }
                .ok_or_else(|| usage_error(ctx, "找不到用户主目录，请用 --dest 指定安装位置"))?;
            Ok(base.join(".claude").join("skills").join("fmn"))
        }
        "codex" => {
            let base = if project { project_dir() } else { home_dir() }
                .ok_or_else(|| usage_error(ctx, "找不到用户主目录，请用 --dest 指定安装位置"))?;
            Ok(base.join(".codex").join("skills").join("fmn"))
        }
        "generic" => {
            let base = project_dir()
                .ok_or_else(|| usage_error(ctx, "找不到当前目录，请用 --dest 指定安装位置"))?;
            Ok(base.join(".agents").join("skills").join("fmn"))
        }
        other => Err(usage_error(
            ctx,
            format!("不支持的 agent：{other}（可用：claude / codex / generic）"),
        )),
    }
}

/// 解析 frontmatter：返回 `键 → 值`（嵌套键写成 `父.子`）。
fn parse_frontmatter(text: &str) -> Option<Vec<(String, String)>> {
    let rest = text.strip_prefix("---")?;
    let rest = rest
        .strip_prefix("\r\n")
        .or_else(|| rest.strip_prefix('\n'))?;
    let end = rest.find("\n---")?;
    let body = &rest[..end];

    let mut entries: Vec<(String, String)> = Vec::new();
    let mut current: Option<String> = None;
    for line in body.lines() {
        if line.trim().is_empty() {
            continue;
        }
        let indented = line.starts_with(' ') || line.starts_with('\t');
        let trimmed = line.trim();
        if indented {
            let Some(parent) = current.clone() else {
                continue;
            };
            match trimmed.split_once(':') {
                Some((key, value)) => {
                    let key = key.trim().to_string();
                    let value = value
                        .trim()
                        .trim_matches('"')
                        .trim_matches('\'')
                        .to_string();
                    entries.push((format!("{parent}.{key}"), value));
                }
                None => {
                    // 续行：并到父键的值里。
                    if let Some(last) = entries.iter_mut().rev().find(|item| item.0 == parent) {
                        last.1 = format!("{} {}", last.1, trimmed).trim().to_string();
                    }
                }
            }
            continue;
        }
        let Some((key, value)) = trimmed.split_once(':') else {
            current = None;
            continue;
        };
        let key = key.trim().to_string();
        let value = value
            .trim()
            .trim_matches('"')
            .trim_matches('\'')
            .to_string();
        current = Some(key.clone());
        entries.push((key, value));
    }
    Some(entries)
}

/// 取 frontmatter 里的某个值。
fn front_value(entries: &[(String, String)], key: &str) -> Option<String> {
    entries
        .iter()
        .find(|item| item.0 == key)
        .map(|item| item.1.clone())
}

/// 去掉围栏代码块与行内代码，只留正文。
fn strip_code(text: &str) -> String {
    let mut out = String::new();
    let mut in_fence = false;
    for line in text.lines() {
        if line.trim_start().starts_with("```") {
            in_fence = !in_fence;
            continue;
        }
        if in_fence {
            continue;
        }
        let mut cleaned = String::new();
        let mut in_inline = false;
        for ch in line.chars() {
            if ch == '`' {
                in_inline = !in_inline;
                continue;
            }
            if !in_inline {
                cleaned.push(ch);
            }
        }
        out.push_str(&cleaned);
        out.push('\n');
    }
    out
}

/// 正文里出现的 `fmn <命令>`（只取命令名）。
fn mentioned_commands(text: &str) -> Vec<String> {
    let cleaned = strip_code(text);
    let mut out: Vec<String> = Vec::new();
    for (index, _) in cleaned.match_indices("fmn ") {
        let start = index + 4;
        let mut end = start;
        for (offset, ch) in cleaned[start..].char_indices() {
            if ch.is_alphanumeric() || ch == '-' || ch == '_' {
                end = start + offset + ch.len_utf8();
            } else {
                break;
            }
        }
        if end > start {
            out.push(cleaned[start..end].to_string());
        }
    }
    out
}

/// 命令面里的顶层命令名。
fn command_names() -> Vec<String> {
    let mut names: Vec<String> = vec!["help".to_string()];
    let Ok(spec) = serde_json::from_str::<Value>(CLI_SPEC) else {
        return names;
    };
    let Some(items) = spec.get("commands").and_then(Value::as_array) else {
        return names;
    };
    for item in items {
        if let Some(name) = item.get("name").and_then(Value::as_str) {
            names.push(name.to_string());
        }
    }
    names
}

/// 命令面里的命令名（含子命令）。
fn known_commands() -> Vec<String> {
    let mut names = command_names();
    let Ok(spec) = serde_json::from_str::<Value>(CLI_SPEC) else {
        return names;
    };
    let Some(items) = spec.get("commands").and_then(Value::as_array) else {
        return names;
    };
    for item in items {
        let Some(name) = item.get("name").and_then(Value::as_str) else {
            continue;
        };
        let Some(subs) = item.get("subcommands").and_then(Value::as_array) else {
            continue;
        };
        for sub in subs {
            if let Some(sub_name) = sub.as_str() {
                names.push(format!("{name} {sub_name}"));
            }
        }
    }
    names
}

/// 一条校验结论。
struct Finding {
    code: &'static str,
    message: String,
    fatal: bool,
}

impl Finding {
    fn fatal(code: &'static str, message: String) -> Self {
        Self {
            code,
            message,
            fatal: true,
        }
    }

    fn warning(code: &'static str, message: String) -> Self {
        Self {
            code,
            message,
            fatal: false,
        }
    }

    fn to_json(&self) -> Value {
        json!({ "code": self.code, "message": self.message, "fatal": self.fatal })
    }
}

/// 校验内嵌的 skill。
fn check_embedded() -> Vec<Finding> {
    let mut findings: Vec<Finding> = Vec::new();

    let Some(entries) = parse_frontmatter(SKILL_MD) else {
        findings.push(Finding::fatal(
            "FRONTMATTER_MISSING",
            "SKILL.md 缺少 YAML frontmatter".to_string(),
        ));
        return findings;
    };

    for (key, _) in &entries {
        if key.contains('.') {
            continue;
        }
        if !ALLOWED_KEYS.contains(&key.as_str()) {
            findings.push(Finding::fatal(
                "FRONTMATTER_KEY",
                format!("frontmatter 含不允许的键「{key}」（只允许 name / description / license / metadata / allowed-tools）"),
            ));
        }
    }

    match front_value(&entries, "name") {
        None => findings.push(Finding::fatal(
            "FRONTMATTER_KEY",
            "frontmatter 缺少 name".to_string(),
        )),
        Some(name) => {
            if name != "fmn" {
                findings.push(Finding::fatal(
                    "NAME_MISMATCH",
                    format!("name 必须等于目录名 fmn，当前为「{name}」"),
                ));
            }
        }
    }

    match front_value(&entries, "description") {
        None => findings.push(Finding::fatal(
            "FRONTMATTER_KEY",
            "frontmatter 缺少 description".to_string(),
        )),
        Some(description) => {
            if description.is_empty() {
                findings.push(Finding::fatal(
                    "DESCRIPTION_EMPTY",
                    "description 不能为空".to_string(),
                ));
            }
            if description.chars().count() > DESCRIPTION_LIMIT {
                findings.push(Finding::fatal(
                    "DESCRIPTION_TOO_LONG",
                    format!(
                        "description 长度 {} 超过 {DESCRIPTION_LIMIT}",
                        description.chars().count()
                    ),
                ));
            }
            if description.contains('\n') {
                findings.push(Finding::fatal(
                    "DESCRIPTION_NOT_SINGLE_LINE",
                    "description 必须是单行".to_string(),
                ));
            }
            if description
                .chars()
                .any(|ch| ('\u{4E00}'..='\u{9FFF}').contains(&ch))
            {
                findings.push(Finding::fatal(
                    "DESCRIPTION_NOT_ENGLISH",
                    "description 必须是英文".to_string(),
                ));
            }
        }
    }

    let version = env!("CARGO_PKG_VERSION");
    match front_value(&entries, "metadata.version") {
        None => findings.push(Finding::fatal(
            "VERSION_MISSING",
            "frontmatter metadata 缺少 version".to_string(),
        )),
        Some(value) => {
            if value != version {
                findings.push(Finding::fatal(
                    "VERSION_MISMATCH",
                    format!("metadata.version 为 {value}，应为 {version}"),
                ));
            }
        }
    }

    // 引用文件：SKILL.md 里提到的 references/*.md 必须在内嵌文件表里。
    let body = SKILL_MD
        .split_once("\n---")
        .map(|(_, rest)| rest)
        .unwrap_or(SKILL_MD);
    for name in referenced_files(body) {
        let path = format!("references/{name}");
        if !EMBEDDED.iter().any(|file| file.path == path) {
            findings.push(Finding::fatal(
                "MISSING_REFERENCE",
                format!("SKILL.md 引用了不存在的 {path}"),
            ));
        }
    }
    // 内嵌的参考文档必须被正文引用。
    for file in EMBEDDED {
        if !file.path.starts_with("references/") {
            continue;
        }
        let path = file.path;
        let name = path.trim_start_matches("references/");
        if !body.contains(&format!("references/{name}")) {
            findings.push(Finding::warning(
                "UNREFERENCED_REFERENCE",
                format!("{path} 没有被 SKILL.md 引用"),
            ));
        }
    }

    // 正文里出现的命令必须真实存在。
    let known = known_commands();
    for command in mentioned_commands(body) {
        if !known.contains(&command) {
            findings.push(Finding::fatal(
                "UNKNOWN_COMMAND",
                format!("正文出现不存在的命令「fmn {command}」"),
            ));
        }
    }

    findings
}

/// 正文里引用的 `references/*.md` 文件名。
fn referenced_files(body: &str) -> Vec<String> {
    let mut names: Vec<String> = Vec::new();
    let mut rest = body;
    while let Some(index) = rest.find("references/") {
        let after = &rest[index + "references/".len()..];
        let name: String = after
            .chars()
            .take_while(|ch| ch.is_alphanumeric() || *ch == '.' || *ch == '-' || *ch == '_')
            .collect();
        rest = &after[name.len()..];
        if name.ends_with(".md") && !names.contains(&name) {
            names.push(name);
        }
    }
    names
}

/// 候选的已安装副本。
fn installed_candidates() -> Vec<PathBuf> {
    let mut out: Vec<PathBuf> = Vec::new();
    if let Some(home) = home_dir() {
        out.push(home.join(".claude").join("skills").join("fmn"));
        out.push(home.join(".codex").join("skills").join("fmn"));
    }
    if let Some(project) = project_dir() {
        out.push(project.join(".agents").join("skills").join("fmn"));
        out.push(project.join(".claude").join("skills").join("fmn"));
        out.push(project.join(".codex").join("skills").join("fmn"));
    }
    out
}

/// 比对已安装副本与内嵌内容。
fn check_installed() -> Vec<(PathBuf, Vec<Finding>)> {
    let mut out: Vec<(PathBuf, Vec<Finding>)> = Vec::new();
    for candidate in installed_candidates() {
        if !candidate.is_dir() {
            continue;
        }
        let mut findings: Vec<Finding> = Vec::new();
        for file in EMBEDDED {
            let path = candidate.join(file.path);
            match fs::read_to_string(&path) {
                Ok(text) if text == file.content => {}
                Ok(_) => findings.push(Finding::fatal(
                    "DRIFT",
                    format!("{} 与内嵌内容不一致（用 --force 重装）", file.path),
                )),
                Err(_) => findings.push(Finding::fatal(
                    "MISSING_FILE",
                    format!("已安装副本缺少 {}", file.path),
                )),
            }
        }
        out.push((candidate, findings));
    }
    out
}

/// `fmn skill`：查看、安装或校验 skill。
pub fn run(ctx: &mut Context, action: &SkillAction) -> CmdResult {
    match action {
        SkillAction::Show | SkillAction::Print => {
            let text = SKILL_MD.to_string();
            ctx.print(json!({ "path": "SKILL.md", "content": SKILL_MD }), || text);
            Ok(0)
        }
        SkillAction::Path => {
            let target = install_target(ctx, "generic", None, false)?;
            let data = json!({
                "path": target.to_string_lossy(),
                "agents": {
                    "claude": home_dir().map(|home| home.join(".claude").join("skills").join("fmn").to_string_lossy().to_string()),
                    "codex": home_dir().map(|home| home.join(".codex").join("skills").join("fmn").to_string_lossy().to_string()),
                    "generic": target.to_string_lossy(),
                },
            });
            let text = target.to_string_lossy().to_string();
            ctx.print(data, || text);
            Ok(0)
        }
        SkillAction::Install {
            agent,
            dest,
            project,
            force,
        } => install(ctx, agent, dest.as_deref(), *project, *force),
        SkillAction::Doctor => doctor(ctx),
    }
}

/// `fmn skill install`：复制整个目录。
fn install(
    ctx: &mut Context,
    agent: &str,
    dest: Option<&Path>,
    project: bool,
    force: bool,
) -> CmdResult {
    let target = install_target(ctx, agent, dest, project)?;

    // 已存在且内容不同 → 必须 --force（文件不存在只是「还没装」，不算冲突）。
    let mut differs = false;
    for file in EMBEDDED {
        let path = target.join(file.path);
        if fs::read_to_string(&path).is_ok_and(|text| text != file.content) {
            differs = true;
        }
    }
    if differs && !force {
        return Err(CliError::new(
            "CONFLICT",
            format!(
                "目标已存在且内容不同：{}（加 --force 覆盖）",
                target.to_string_lossy()
            ),
        )
        .with_hint("fmn skill install --force"));
    }

    for file in EMBEDDED {
        let path = target.join(file.path);
        if let Some(parent) = path.parent() {
            fs::create_dir_all(parent)
                .map_err(|error| CliError::new("IO", format!("创建目录失败：{error}")))?;
        }
        fs::write(&path, file.content)
            .map_err(|error| CliError::new("IO", format!("写入 {} 失败：{error}", file.path)))?;
    }

    // 安装标记：让 `uninstall` 只删自己装过的目录。
    let marker = json!({
        "installedBy": "fmn",
        "version": env!("CARGO_PKG_VERSION"),
        "files": EMBEDDED.iter().map(|file| file.path).collect::<Vec<&str>>(),
    });
    let marker_text = serde_json::to_string_pretty(&marker).unwrap_or_default();
    let _ = fs::write(target.join(MARKER_FILE), marker_text);

    let recorded = record_install(&ctx.data_dir, &target, agent);

    let data = json!({
        "path": target.to_string_lossy(),
        "agent": agent,
        "project": project,
        "files": EMBEDDED.iter().map(|file| file.path).collect::<Vec<&str>>(),
        "recorded": recorded,
    });
    let text = format!(
        "已安装到 {}（{} 个文件）",
        target.to_string_lossy(),
        EMBEDDED.len()
    );
    ctx.print(data, || text);
    Ok(0)
}

/// `fmn skill doctor`：校验内嵌 skill 与已安装副本。
fn doctor(ctx: &mut Context) -> CmdResult {
    let mut findings = check_embedded();
    let installed = check_installed();
    for (path, items) in &installed {
        for finding in items {
            findings.push(Finding {
                code: finding.code,
                message: format!("{}：{}", path.to_string_lossy(), finding.message),
                fatal: finding.fatal,
            });
        }
    }

    let fatal: Vec<&Finding> = findings.iter().filter(|item| item.fatal).collect();
    let warnings: Vec<&Finding> = findings.iter().filter(|item| !item.fatal).collect();
    let data = json!({
        "ok": fatal.is_empty(),
        "issues": fatal.iter().map(|item| item.to_json()).collect::<Vec<Value>>(),
        "warnings": warnings.iter().map(|item| item.to_json()).collect::<Vec<Value>>(),
        "installed": installed.iter().map(|(path, _)| path.to_string_lossy().to_string()).collect::<Vec<String>>(),
        "version": env!("CARGO_PKG_VERSION"),
    });

    let mut lines: Vec<String> = Vec::new();
    if fatal.is_empty() {
        lines.push(format!("skill 校验通过（{} 个文件）", EMBEDDED.len()));
    } else {
        lines.push(format!("发现 {} 个问题：", fatal.len()));
        for item in &fatal {
            lines.push(format!("  {}：{}", item.code, item.message));
        }
    }
    for item in &warnings {
        lines.push(format!("  提醒：{}", item.message));
    }
    for (path, items) in &installed {
        if items.is_empty() {
            lines.push(format!("已安装副本一致：{}", path.to_string_lossy()));
        }
    }

    let text = lines.join("\n");
    ctx.print(data, || text);
    Ok(if fatal.is_empty() { 0 } else { 1 })
}

/// `fmn completion <shell>`：输出补全脚本。
pub fn completion(ctx: &mut Context, shell: &str) -> CmdResult {
    let script = match shell.trim().to_lowercase().as_str() {
        "bash" => bash_script(),
        "zsh" => zsh_script(),
        "fish" => fish_script(),
        "powershell" | "pwsh" => powershell_script(),
        other => {
            return Err(usage_error(
                ctx,
                format!("不支持的 shell：{other}（可用：bash / zsh / fish / powershell）"),
            ));
        }
    };
    let data = json!({ "shell": shell.trim(), "script": script });
    ctx.print(data, || script);
    Ok(0)
}

/// 补全脚本里的命令清单（保证包含全部命令名）。
fn command_list() -> String {
    command_names().join(" ")
}

/// bash 补全。
fn bash_script() -> String {
    format!(
        r#"# fmn bash completion
# 用法：eval "$(fmn completion bash)"
_fmn_completion() {{
    local cur commands
    COMPREPLY=()
    cur="${{COMP_WORDS[COMP_CWORD]}}"
    commands="{commands}"
    if [ "$COMP_CWORD" -eq 1 ]; then
        COMPREPLY=( $(compgen -W "$commands" -- "$cur") )
        return 0
    fi
    case "${{COMP_WORDS[1]}}" in
        skill)
            COMPREPLY=( $(compgen -W "show print path install doctor" -- "$cur") )
            return 0
            ;;
        completion)
            COMPREPLY=( $(compgen -W "bash zsh fish powershell" -- "$cur") )
            return 0
            ;;
        config)
            COMPREPLY=( $(compgen -W "path show" -- "$cur") )
            return 0
            ;;
    esac
    COMPREPLY=( $(compgen -f -- "$cur") )
    return 0
}}
complete -F _fmn_completion fmn
"#,
        commands = command_list()
    )
}

/// zsh 补全。
fn zsh_script() -> String {
    format!(
        r#"#compdef fmn
# fmn zsh completion：用 eval "$(fmn completion zsh)"
_fmn() {{
    local -a commands
    commands=({commands})
    if (( CURRENT == 2 )); then
        case "${{words[2]}}" in
            skill) _values '子命令' show print path install doctor ;;
            completion) _values 'shell' bash zsh fish powershell ;;
            config) _values '子命令' path show ;;
            *) _files ;;
        esac
        return
    fi
    _describe '命令' commands
}}
compdef _fmn fmn
"#,
        commands = command_list()
    )
}

/// fish 补全。
fn fish_script() -> String {
    let mut lines: Vec<String> = vec![
        "# fmn fish completion：用 fmn completion fish | source".to_string(),
        "complete -c fmn -f".to_string(),
    ];
    for name in command_names() {
        lines.push(format!(
            "complete -c fmn -n '__fish_use_subcommand' -a {name}"
        ));
    }
    lines.push("complete -c fmn -n '__fish_seen_subcommand_from skill' -a 'show print path install doctor'".to_string());
    lines.push(
        "complete -c fmn -n '__fish_seen_subcommand_from completion' -a 'bash zsh fish powershell'"
            .to_string(),
    );
    lines
        .push("complete -c fmn -n '__fish_seen_subcommand_from config' -a 'path show'".to_string());
    lines.join("\n")
}

/// powershell 补全。
fn powershell_script() -> String {
    let commands = command_names()
        .iter()
        .map(|name| format!("'{name}'"))
        .collect::<Vec<String>>()
        .join(",");
    format!(
        r#"# fmn powershell completion：用 fmn completion powershell | Out-String | Invoke-Expression
Register-ArgumentCompleter -Native -CommandName fmn -ScriptBlock {{
    param($wordToComplete, $commandAst, $cursorPosition)
    $commands = @({commands})
    $commands | Where-Object {{ $_ -like "$wordToComplete*" }} | ForEach-Object {{
        [System.Management.Automation.CompletionResult]::new($_, $_, 'ParameterValue', $_)
    }}
}}
"#
    )
}
