//! 命令行参数定义（命令面以 `spec/cli-commands.json` 为唯一来源）。

use std::path::PathBuf;

use clap::{Parser, Subcommand};

/// FormatName 命令行工具：与桌面端共享同一套领域规则（六步批量重命名）。
#[derive(Debug, Parser)]
#[command(
    name = "fmn",
    version,
    about = "FormatName 命令行工具（六步批量重命名）",
    disable_help_subcommand = true
)]
pub struct Cli {
    /// 以 JSON 输出（供脚本与 AI 消费）。
    #[arg(long, global = true)]
    pub json: bool,
    /// 只输出错误。
    #[arg(long, global = true)]
    pub quiet: bool,
    /// 关闭颜色（默认在非 TTY 自动关闭）。
    #[arg(long, global = true)]
    pub no_color: bool,
    /// 输出语言：zh-CN / zh-TW / en。
    #[arg(long, global = true, value_name = "LANG")]
    pub lang: Option<String>,
    /// 指定数据目录（等价于旧的 --config）。
    #[arg(long, global = true, value_name = "DIR")]
    pub data_dir: Option<PathBuf>,
    /// 使用独立状态，不复用已安装桌面版的数据。
    #[arg(long, global = true)]
    pub isolated: bool,
    /// 显式使用已安装桌面版的状态。
    #[arg(long, global = true)]
    pub app_state: bool,
    /// 指定数据目录（兼容旧名）。
    #[arg(long, global = true, value_name = "PATH")]
    pub config: Option<PathBuf>,
    /// 子命令。
    #[command(subcommand)]
    pub command: Command,
}

/// 子命令。
#[derive(Debug, Subcommand)]
pub enum Command {
    /// 进度摘要 + 下一步建议 + 状态来源。
    Status,
    /// 自检：版本、数据目录、状态文件、锁、安装版探测、PATH。
    Doctor,
    /// 已安装的桌面版：路径、版本、数据目录、探测来源。
    App,
    /// 数据目录与状态文件路径。
    Config {
        /// 子动作。
        #[command(subcommand)]
        action: Option<ConfigAction>,
    },
    /// 导入花名册（xlsx / xls / csv / tsv）。
    Roster {
        /// 花名册文件路径（`-` 表示标准输入）。
        file: Option<String>,
        /// 工作表名或 1 起始的序号。
        #[arg(long)]
        sheet: Option<String>,
        /// 强制分隔符（单个字符）。
        #[arg(long)]
        delimiter: Option<String>,
        /// 首行不是表头。
        #[arg(long)]
        no_header: bool,
    },
    /// 查看或设置参与匹配的关键词列。
    Keywords {
        /// 列出列统计与推荐。
        #[arg(long)]
        list: bool,
        /// 只输出推荐的列名。
        #[arg(long)]
        suggest: bool,
        /// 解释每一列为什么被推荐或跳过。
        #[arg(long)]
        explain: bool,
        /// 设置关键词（逗号分隔）。
        #[arg(long, value_name = "A,B")]
        set: Option<String>,
        /// 策略开关，形如 `shortNumericDigits=3,longTextLimit=24`。
        #[arg(long, value_name = "K=V,...")]
        policy: Option<String>,
    },
    /// 查看或设置命名格式。
    Format {
        /// 列出预设。
        #[arg(long)]
        list: bool,
        /// 使用预设（all / name_id / id_name / name / id）。
        #[arg(long)]
        preset: Option<String>,
        /// 自定义模板，形如 `{姓名}-{学号}`。
        #[arg(long)]
        custom: Option<String>,
    },
    /// 列出待重命名的文件。
    Files {
        /// 作业文件夹。
        #[arg(long)]
        folder: Option<String>,
        /// 递归子目录。
        #[arg(long)]
        recursive: bool,
        /// 包含的 glob（可重复）。
        #[arg(long)]
        include: Vec<String>,
        /// 排除的 glob（可重复）。
        #[arg(long)]
        exclude: Vec<String>,
        /// 排序：natural / name / mtime / size。
        #[arg(long)]
        sort: Option<String>,
        /// 从文件读取文件名清单。
        #[arg(long)]
        paste_file: Option<String>,
        /// 从标准输入读取文件名清单。
        #[arg(long)]
        stdin: bool,
    },
    /// 把文件对应到花名册行。
    Map {
        /// 自动匹配。
        #[arg(long)]
        auto: bool,
        /// 自动匹配策略：strict / balanced。
        #[arg(long)]
        strategy: Option<String>,
        /// 手动映射，形如 `文件=行号`。
        #[arg(long, value_name = "FILE=ROW")]
        set: Vec<String>,
        /// 自定义名字，形如 `文件=新名字`。
        #[arg(long, value_name = "FILE=NAME")]
        custom: Vec<String>,
        /// 取消映射的文件。
        #[arg(long)]
        unmap: Vec<String>,
        /// 清空全部映射。
        #[arg(long)]
        clear: bool,
        /// 列出当前映射。
        #[arg(long)]
        list: bool,
    },
    /// 生成重命名计划但不执行。
    Plan {
        /// 冲突策略：suffix / skip / fail。
        #[arg(long)]
        on_conflict: Option<String>,
        /// 导出 JSON 报告。
        #[arg(long)]
        report: Option<String>,
    },
    /// 执行重命名（默认演练，需 --yes 才真正改盘）。
    Run {
        /// 只演练（默认行为）。
        #[arg(long)]
        dry_run: bool,
        /// 真正执行。
        #[arg(long)]
        yes: bool,
        /// 冲突策略：suffix / skip / fail。
        #[arg(long)]
        on_conflict: Option<String>,
        /// 导出 JSON 报告。
        #[arg(long)]
        report: Option<String>,
    },
    /// 依据 manifest 撤销上一次重命名。
    Undo {
        /// 指定 manifest 路径。
        #[arg(long)]
        manifest: Option<String>,
        /// 只演练（默认行为）。
        #[arg(long)]
        dry_run: bool,
        /// 真正执行。
        #[arg(long)]
        yes: bool,
    },
    /// 校验当前状态与磁盘是否一致。
    Verify,
    /// 查看、安装或校验 fmn skill。
    Skill {
        /// 子动作。
        #[command(subcommand)]
        action: SkillAction,
    },
    /// 输出 shell 补全脚本。
    Completion {
        /// 目标 shell：bash / zsh / fish / powershell。
        shell: String,
    },
    /// 移除 fmn 自身安装的文件与状态（默认演练）。
    Uninstall {
        /// 只演练（默认行为）。
        #[arg(long)]
        dry_run: bool,
        /// 真正执行。
        #[arg(long)]
        yes: bool,
    },
}

/// `fmn config` 的子动作。
#[derive(Debug, Subcommand)]
pub enum ConfigAction {
    /// 打印路径（默认）。
    Path,
    /// 打印完整状态 JSON。
    Show,
}

/// `fmn skill` 的子动作。
#[derive(Debug, Subcommand)]
pub enum SkillAction {
    /// 输出内置 skill 原文。
    Show,
    /// 输出内置 skill 原文（供管道）。
    Print,
    /// 打印将要安装到的路径。
    Path,
    /// 安装 skill。
    Install {
        /// 目标 agent：claude / codex / generic。
        #[arg(long, default_value = "generic")]
        agent: String,
        /// 目标目录。
        #[arg(long)]
        dest: Option<PathBuf>,
        /// 安装到当前项目。
        #[arg(long)]
        project: bool,
        /// 已存在时强制覆盖。
        #[arg(long)]
        force: bool,
    },
    /// 校验内置 skill 与已安装副本。
    Doctor,
}
