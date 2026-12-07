//! 运行上下文：全局选项、状态来源、状态读写与输出。

use std::path::PathBuf;

use formatname_core::types::WorkflowState;
use formatname_platform::data_dir::{self, DataDirOptions, DataDirSource};
use formatname_platform::discovery::detect_app;
use formatname_platform::state::{self, StateError, StateSource};
use serde_json::Value;

use crate::args::Cli;
use crate::envelope::{self, Meta};
use crate::messages::Lang;

/// CLI 内部错误：带错误码与提示。
#[derive(Debug)]
pub struct CliError {
    pub code: String,
    pub message: String,
    pub hint: Option<String>,
    pub details: Value,
}

impl CliError {
    /// 构造一个错误。
    pub fn new(code: &str, message: impl Into<String>) -> Self {
        Self {
            code: code.to_string(),
            message: message.into(),
            hint: None,
            details: Value::Null,
        }
    }

    /// 附加提示。
    pub fn with_hint(mut self, hint: impl Into<String>) -> Self {
        self.hint = Some(hint.into());
        self
    }

    /// 附加明细。
    pub fn with_details(mut self, details: Value) -> Self {
        self.details = details;
        self
    }

    /// 状态未就绪（退出码 3）。
    pub fn blocked(message: impl Into<String>, hint: impl Into<String>) -> Self {
        Self::new("BLOCKED", message).with_hint(hint)
    }
}

impl From<StateError> for CliError {
    fn from(error: StateError) -> Self {
        CliError::new(error.code(), error.to_string())
    }
}

/// 命令的返回值：进程退出码。
pub type CmdResult = Result<i32, CliError>;

/// 运行上下文。
pub struct Context {
    pub json: bool,
    pub quiet: bool,
    pub no_color: bool,
    pub lang: Lang,
    pub meta: Meta,
    pub data_dir: PathBuf,
    pub state_source: StateSource,
    pub state: Option<WorkflowState>,
    /// 状态文件路径。
    pub state_path: PathBuf,
}

impl Context {
    /// 解析全局选项、定位数据目录并载入状态。
    pub fn load(cli: &Cli) -> Result<Self, CliError> {
        let lang = match cli.lang.as_deref() {
            Some(value) => Lang::parse(value)
                .ok_or_else(|| CliError::new("USAGE", format!("不支持的语言：{value}")))?,
            None => Lang::ZhCn,
        };

        let explicit = cli
            .data_dir
            .clone()
            .or_else(|| cli.config.clone())
            .map(|path| {
                if path.is_dir() {
                    path
                } else {
                    path.parent().map(PathBuf::from).unwrap_or(path)
                }
            });

        let app = detect_app();
        let app_data_dir = app.as_ref().and_then(|found| found.data_dir.clone());

        let mut options = DataDirOptions {
            explicit,
            isolated: cli.isolated,
            app_data_dir,
            exe_path: std::env::current_exe().ok(),
            app_exe_path: app.as_ref().map(|found| found.exe.clone()),
            env_dir: data_dir::env_data_dir(),
            temp_dir: None,
        };
        if cli.app_state {
            options.isolated = false;
        }
        if cli.isolated {
            options.app_data_dir = None;
        }

        let resolved = data_dir::resolve_data_dir(&options);
        let state_source = match resolved.source {
            DataDirSource::App => StateSource::App,
            DataDirSource::Explicit | DataDirSource::Env => StateSource::DataDir,
            _ => StateSource::DataDir,
        };

        let state_path = data_dir::state_file(&resolved.path);
        let state = state::load_state(&state_path).map_err(CliError::from)?;

        Ok(Self {
            json: cli.json,
            quiet: cli.quiet,
            no_color: cli.no_color,
            lang,
            meta: Meta {
                version: env!("CARGO_PKG_VERSION").to_string(),
                state_source: state_source.as_str().to_string(),
                data_dir: resolved.path.to_string_lossy().to_string(),
            },
            data_dir: resolved.path,
            state_source,
            state,
            state_path,
        })
    }

    /// 当前状态（未载入时返回空状态）。
    pub fn state_or_empty(&self) -> WorkflowState {
        self.state.clone().unwrap_or_else(empty_state)
    }

    /// 写回状态（取锁 + revision 校验）。
    pub fn save_state(&mut self, next: &WorkflowState) -> Result<u64, CliError> {
        let revision = state::save_state(&self.state_path, next, None)?;
        self.state = Some(next.clone());
        Ok(revision)
    }

    /// 打印成功结果：JSON 模式走信封，人类可读模式走回调。
    pub fn print(&self, data: Value, human: impl FnOnce() -> String) {
        if self.json {
            println!(
                "{}",
                serde_json::to_string_pretty(&envelope::ok(data, &self.meta)).unwrap_or_default()
            );
            return;
        }
        if self.quiet {
            return;
        }
        println!("{}", human());
    }

    /// 打印失败结果并返回退出码。
    pub fn fail(&self, error: &CliError) -> i32 {
        if self.json {
            println!(
                "{}",
                serde_json::to_string_pretty(&envelope::err(
                    &error.code,
                    &error.message,
                    error.hint.as_deref(),
                    error.details.clone(),
                    &self.meta,
                ))
                .unwrap_or_default()
            );
        } else if !self.quiet {
            eprintln!("错误：{}", error.message);
            if let Some(hint) = &error.hint {
                eprintln!("提示：{hint}");
            }
        }
        envelope::exit_code_for(&error.code)
    }

    /// 按码表取文案。
    pub fn message(&self, section: &str, code: &str) -> String {
        crate::messages::message(self.lang, section, code)
    }

    /// 按码表取文案并替换占位符。
    pub fn message_with(&self, section: &str, code: &str, params: &[(&str, String)]) -> String {
        crate::messages::message_with(self.lang, section, code, params)
    }
}

/// 造一份空状态。
pub fn empty_state() -> WorkflowState {
    WorkflowState {
        step: 1,
        roster_fingerprint: String::new(),
        roster: None,
        selected_keywords: Vec::new(),
        format_segments: Vec::new(),
        file_source: formatname_core::types::FileSourceState {
            mode: formatname_core::types::FileSourceMode::PastedList,
            pasted_text: None,
            folder_path: None,
            entries: Vec::new(),
        },
        mappings: Vec::new(),
        version: formatname_core::types::STATE_SCHEMA_VERSION,
        revision: 0,
        updated_at: String::new(),
    }
}
