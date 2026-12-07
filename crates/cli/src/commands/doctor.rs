//! `fmn doctor`：自检版本、数据目录、状态文件、锁、安装版探测、PATH 与 skill。
//!
//! 每一项给「正常 / 注意 / 异常 + 说明」；出现「异常」时退出码为 1。
//! 自检**只读**：不写状态、不取锁、不联网。

use std::fs;
use std::path::PathBuf;

use serde_json::{Value, json};

use crate::commands::status::app_info;
use crate::context::{CmdResult, Context};
use crate::envelope::exit;
use crate::messages::Lang;

/// 自检项的等级。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Level {
    /// 正常。
    Ok,
    /// 注意：不影响使用，但要提醒。
    Warn,
    /// 异常：影响使用。
    Fail,
}

impl Level {
    /// 稳定的短标识（写进 JSON）。
    fn as_str(self) -> &'static str {
        match self {
            Level::Ok => "ok",
            Level::Warn => "warn",
            Level::Fail => "fail",
        }
    }
}

/// 一个自检项。
struct Check {
    /// 项目名。
    name: String,
    /// 等级。
    level: Level,
    /// 说明。
    detail: String,
    /// 建议动作。
    hint: Option<String>,
}

/// `fmn doctor`。
pub fn run(ctx: &mut Context) -> CmdResult {
    let checks = vec![
        check_version(ctx),
        check_data_dir(ctx),
        check_writable(ctx),
        check_state_file(ctx),
        check_lock(ctx),
        check_app(ctx),
        check_path(ctx),
        check_skill(ctx),
        check_color(ctx),
        check_messages(ctx),
    ];

    let problems = checks
        .iter()
        .filter(|item| item.level == Level::Fail)
        .count();
    let warnings = checks
        .iter()
        .filter(|item| item.level == Level::Warn)
        .count();

    let data = json!({
        "checks": checks
            .iter()
            .map(|item| json!({
                "name": item.name,
                "level": item.level.as_str(),
                "detail": item.detail,
                "hint": item.hint,
            }))
            .collect::<Vec<_>>(),
        "ok": problems == 0,
        "problems": problems,
        "warnings": warnings,
        "dataDir": ctx.meta.data_dir,
        "stateFile": ctx.state_path.to_string_lossy(),
        "stateSource": ctx.meta.state_source,
    });

    let lang = ctx.lang;
    let (ok_mark, warn_mark, fail_mark) = match lang {
        Lang::En => ("OK", "WARN", "FAIL"),
        Lang::ZhTw => ("正常", "注意", "異常"),
        Lang::ZhCn => ("正常", "注意", "异常"),
    };
    let human = move || {
        let mut lines = Vec::new();
        lines.push(match lang {
            Lang::En => format!("Self check: {problems} problem(s), {warnings} warning(s)"),
            _ => format!("自检：{problems} 项异常，{warnings} 项注意"),
        });
        for item in &checks {
            let mark = match item.level {
                Level::Ok => ok_mark,
                Level::Warn => warn_mark,
                Level::Fail => fail_mark,
            };
            lines.push(format!("[{mark}] {}：{}", item.name, item.detail));
            if let Some(hint) = &item.hint {
                lines.push(format!("    → {hint}"));
            }
        }
        lines.join("\n")
    };

    ctx.print(data, human);
    Ok(if problems == 0 { exit::OK } else { exit::ERROR })
}

/// 颜色输出：是否被 `--no-color` 关掉。
fn check_color(ctx: &Context) -> Check {
    Check {
        name: match ctx.lang {
            Lang::En => "Color output".to_string(),
            _ => "颜色输出".to_string(),
        },
        level: Level::Ok,
        detail: if ctx.no_color {
            match ctx.lang {
                Lang::En => "disabled by --no-color".to_string(),
                _ => "已通过 --no-color 关闭".to_string(),
            }
        } else {
            match ctx.lang {
                Lang::En => "auto (off when stdout is not a TTY)".to_string(),
                _ => "自动（输出不是终端时关闭）".to_string(),
            }
        },
        hint: None,
    }
}

/// 文案码表：三语的键集合是否一致。
fn check_messages(ctx: &Context) -> Check {
    let matched = crate::messages::code_sets_match();
    Check {
        name: match ctx.lang {
            Lang::En => "Message tables".to_string(),
            _ => "文案码表".to_string(),
        },
        level: if matched { Level::Ok } else { Level::Fail },
        detail: match (ctx.lang, matched) {
            (Lang::En, true) => "zh-CN / zh-TW / en share the same keys".to_string(),
            (Lang::En, false) => "the three message tables have different keys".to_string(),
            (_, true) => "zh-CN / zh-TW / en 的键集合一致".to_string(),
            (_, false) => "三份文案码表的键集合不一致".to_string(),
        },
        hint: if matched {
            None
        } else {
            Some(match ctx.lang {
                Lang::En => "sync spec/messages/{zh-CN,zh-TW,en}.json".to_string(),
                _ => "请同步 spec/messages/{zh-CN,zh-TW,en}.json 的键".to_string(),
            })
        },
    }
}

/// 版本。
fn check_version(ctx: &Context) -> Check {
    Check {
        name: label(ctx, "version"),
        level: Level::Ok,
        detail: format!("fmn {}", ctx.meta.version),
        hint: None,
    }
}

/// 数据目录是否存在。
fn check_data_dir(ctx: &Context) -> Check {
    let dir = &ctx.data_dir;
    if dir.exists() {
        Check {
            name: label(ctx, "data_dir"),
            level: Level::Ok,
            detail: dir.to_string_lossy().to_string(),
            hint: None,
        }
    } else {
        Check {
            name: label(ctx, "data_dir"),
            level: Level::Warn,
            detail: format!("{}（还不存在，首次写入时创建）", dir.to_string_lossy()),
            hint: Some(match ctx.lang {
                Lang::En => "the directory is created on the first write".to_string(),
                _ => "首次写入状态时会自动创建该目录".to_string(),
            }),
        }
    }
}

/// 数据目录是否可写。
fn check_writable(ctx: &Context) -> Check {
    let writable = formatname_platform::data_dir::is_writable(&ctx.data_dir);
    Check {
        name: match ctx.lang {
            Lang::En => "Directory writable".to_string(),
            _ => "目录可写".to_string(),
        },
        level: if writable { Level::Ok } else { Level::Fail },
        detail: if writable {
            match ctx.lang {
                Lang::En => "writable".to_string(),
                _ => "可写".to_string(),
            }
        } else {
            match ctx.lang {
                Lang::En => "not writable".to_string(),
                _ => "不可写".to_string(),
            }
        },
        hint: if writable {
            None
        } else {
            Some(match ctx.lang {
                Lang::En => "use --data-dir to point at a writable directory".to_string(),
                _ => "用 --data-dir 指定一个可写目录".to_string(),
            })
        },
    }
}

/// 状态文件：存在吗、能解析吗、版本对吗。
fn check_state_file(ctx: &Context) -> Check {
    let path = &ctx.state_path;
    let name = label(ctx, "state_file");
    if !path.exists() {
        return Check {
            name,
            level: Level::Warn,
            detail: match ctx.lang {
                Lang::En => "not created yet".to_string(),
                _ => "还没有状态文件".to_string(),
            },
            hint: Some(match ctx.lang {
                Lang::En => "run fmn roster <file> to create it".to_string(),
                _ => "用 fmn roster <文件> 导入花名册后会生成".to_string(),
            }),
        };
    }
    let text = match fs::read_to_string(path) {
        Ok(text) => text,
        Err(error) => {
            return Check {
                name,
                level: Level::Fail,
                detail: format!("{error}"),
                hint: None,
            };
        }
    };
    let value: Value = match serde_json::from_str(&text) {
        Ok(value) => value,
        Err(error) => {
            return Check {
                name,
                level: Level::Fail,
                detail: match ctx.lang {
                    Lang::En => format!("invalid JSON: {error}"),
                    _ => format!("不是合法 JSON：{error}"),
                },
                hint: None,
            };
        }
    };
    match formatname_core::state::sanitize_state(&value) {
        Some(state) => Check {
            name,
            level: Level::Ok,
            detail: format!(
                "{}（schema v{}, revision {}）",
                path.to_string_lossy(),
                state.version,
                state.revision
            ),
            hint: None,
        },
        None => Check {
            name,
            level: Level::Fail,
            detail: match ctx.lang {
                Lang::En => format!(
                    "{} is unreadable or has an unknown version",
                    path.to_string_lossy()
                ),
                _ => format!("{} 无法解析或版本未知", path.to_string_lossy()),
            },
            hint: Some(match ctx.lang {
                Lang::En => "move the file aside to start from step 1".to_string(),
                _ => "把该文件改名备份后即可从第 1 步重新开始".to_string(),
            }),
        },
    }
}

/// 锁文件：有没有残留。
fn check_lock(ctx: &Context) -> Check {
    let lock = formatname_platform::data_dir::lock_file(&ctx.data_dir);
    let name = label(ctx, "lock_file");
    if lock.exists() {
        Check {
            name,
            level: Level::Warn,
            detail: format!("{}（存在残留锁）", lock.to_string_lossy()),
            hint: Some(match ctx.lang {
                Lang::En => {
                    "another fmn may be writing the state; remove the file when nothing is running"
                        .to_string()
                }
                _ => "可能有另一个 fmn 正在写状态；确认没有进程在跑后再删除该文件".to_string(),
            }),
        }
    } else {
        Check {
            name,
            level: Level::Ok,
            detail: match ctx.lang {
                Lang::En => "no stale lock".to_string(),
                _ => "没有残留锁".to_string(),
            },
            hint: None,
        }
    }
}

/// 已安装桌面版探测。
fn check_app(ctx: &Context) -> Check {
    let app = app_info();
    let detected = app
        .get("detected")
        .and_then(Value::as_bool)
        .unwrap_or(false);
    let name = match ctx.lang {
        Lang::En => "Desktop app".to_string(),
        _ => "桌面版".to_string(),
    };
    if detected {
        let version = app
            .get("version")
            .and_then(Value::as_str)
            .unwrap_or_default();
        let path = app.get("path").and_then(Value::as_str).unwrap_or_default();
        let source = app
            .get("source")
            .and_then(Value::as_str)
            .unwrap_or_default();
        Check {
            name,
            level: Level::Ok,
            detail: format!(
                "{path}（{} {version}，{source}）",
                app.get("name")
                    .and_then(Value::as_str)
                    .unwrap_or("FormatName")
            ),
            hint: None,
        }
    } else {
        Check {
            name,
            level: Level::Warn,
            detail: match ctx.lang {
                Lang::En => "not detected".to_string(),
                _ => "未检测到".to_string(),
            },
            hint: Some(match ctx.lang {
                Lang::En => "fmn keeps its own state; use --app-state to reuse the desktop state"
                    .to_string(),
                _ => "fmn 会使用自己的状态；想复用桌面版状态请加 --app-state".to_string(),
            }),
        }
    }
}

/// PATH 里有没有 fmn。
fn check_path(ctx: &Context) -> Check {
    let name = match ctx.lang {
        Lang::En => "PATH".to_string(),
        _ => "PATH".to_string(),
    };
    let found = path_entry();
    match found {
        Some(path) => Check {
            name,
            level: Level::Ok,
            detail: path,
            hint: None,
        },
        None => Check {
            name,
            level: Level::Warn,
            detail: match ctx.lang {
                Lang::En => "fmn is not on PATH".to_string(),
                _ => "PATH 里没有 fmn".to_string(),
            },
            hint: Some(match ctx.lang {
                Lang::En => "add the directory that holds fmn to PATH".to_string(),
                _ => "把 fmn 所在目录加入 PATH".to_string(),
            }),
        },
    }
}

/// PATH 里第一个可用的 fmn。
fn path_entry() -> Option<String> {
    let path = std::env::var_os("PATH")?;
    for dir in std::env::split_paths(&path) {
        for name in executable_names() {
            let candidate = dir.join(name);
            if candidate.is_file() {
                return Some(candidate.to_string_lossy().to_string());
            }
        }
    }
    None
}

/// 当前平台上的可执行文件名。
fn executable_names() -> &'static [&'static str] {
    if cfg!(target_os = "windows") {
        &["fmn.exe", "fmn.cmd", "fmn.bat"]
    } else {
        &["fmn"]
    }
}

/// skill 是否已安装到常见位置。
fn check_skill(ctx: &Context) -> Check {
    let name = match ctx.lang {
        Lang::En => "Skill".to_string(),
        _ => "Skill".to_string(),
    };
    let candidates = skill_candidates();
    let found = candidates.iter().find(|dir| dir.join("SKILL.md").is_file());
    match found {
        Some(dir) => Check {
            name,
            level: Level::Ok,
            detail: dir.to_string_lossy().to_string(),
            hint: None,
        },
        None => Check {
            name,
            level: Level::Warn,
            detail: match ctx.lang {
                Lang::En => "not installed (the built-in copy is still available)".to_string(),
                _ => "尚未安装（内置版本仍可用）".to_string(),
            },
            hint: Some(match ctx.lang {
                Lang::En => "run fmn skill install to install it".to_string(),
                _ => "用 fmn skill install 安装；fmn skill show 可看内置原文".to_string(),
            }),
        },
    }
}

/// skill 的常见安装位置。
fn skill_candidates() -> Vec<PathBuf> {
    let mut dirs: Vec<PathBuf> = Vec::new();
    if let Some(home) = home_dir() {
        dirs.push(home.join(".claude").join("skills").join("fmn"));
        dirs.push(home.join(".codex").join("skills").join("fmn"));
        dirs.push(home.join(".agents").join("skills").join("fmn"));
    }
    if let Ok(current) = std::env::current_dir() {
        dirs.push(current.join(".agents").join("skills").join("fmn"));
        dirs.push(current.join(".claude").join("skills").join("fmn"));
    }
    dirs
}

/// 用户主目录（不引第三方 crate）。
fn home_dir() -> Option<PathBuf> {
    for key in ["HOME", "USERPROFILE"] {
        if let Some(value) = std::env::var_os(key) {
            let path = PathBuf::from(value);
            if path.is_dir() {
                return Some(path);
            }
        }
    }
    None
}

/// 自检项的名字（跟着语言走）。
fn label(ctx: &Context, key: &str) -> String {
    match key {
        "version" => match ctx.lang {
            Lang::En => "Version".to_string(),
            _ => "版本".to_string(),
        },
        "data_dir" => crate::commands::status::cli_text(ctx.lang, "data_dir").to_string(),
        "state_file" => crate::commands::status::cli_text(ctx.lang, "state_file").to_string(),
        "lock_file" => crate::commands::status::cli_text(ctx.lang, "lock_file").to_string(),
        _ => key.to_string(),
    }
}
