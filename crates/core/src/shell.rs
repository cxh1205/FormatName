//! shell 命令生成（spec/shell-commands.md，唯一权威）。
//!
//! 本模块只产出**命令文本**：不执行命令、不读目录、不改文件。
//!
//! 硬约束：
//! - 零文件 IO、零平台 API、零按目标操作系统分支的条件编译；
//! - 不产出任何 UI 文案（shell 标签、分组名留在前端）；
//! - 字符一律按 Unicode 码点处理（`chars()`），不按 UTF-8 字节；
//! - POSIX 转义**单趟**：插入的反斜杠不再参与转义（不能用多次 `replace` 链）。
//!
//! 与 `packages/core-ts/src/shell.ts` 逐字等价，对应夹具
//! `spec/conformance/shell-commands.json`。

use serde::{Deserialize, Serialize};

use crate::types::OSKind;

/// 改名对：与 `packages/core-ts/src/types.ts` 的 `RenamePair` 同形。
pub use crate::types::RenamePair;

/// 五种 shell 的唯一标识。
///
/// 取值集合恰好是 spec §2 列出的五个字符串；序列化用 kebab-case
/// （`powershell` / `cmd` / `git-bash` / `macos-bash` / `linux-bash`）。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
pub enum ShellKind {
    Powershell,
    Cmd,
    GitBash,
    MacosBash,
    LinuxBash,
}

impl ShellKind {
    /// 三种 POSIX shell（Git Bash / macOS Bash / Linux Bash）的重命名命令逐字节相同；
    /// 只有「列目录」命令里的剪贴板程序不同。
    fn is_posix(self) -> bool {
        matches!(
            self,
            ShellKind::GitBash | ShellKind::MacosBash | ShellKind::LinuxBash
        )
    }
}

/// 各系统的默认 shell（纯枚举映射、无文案）。
pub fn default_shell_for(os: OSKind) -> ShellKind {
    match os {
        OSKind::Windows => ShellKind::Powershell,
        OSKind::Macos => ShellKind::MacosBash,
        OSKind::Linux => ShellKind::LinuxBash,
    }
}

/// PowerShell 单引号字符串（spec §4.1）。
///
/// 名字里的每一个 ASCII 单引号写成两个；其它字符一个字节都不改
/// （`$`、反引号、`"`、`\`、通配符都按字面量处理）。
///
/// 逐字符单趟处理，与 spec §9.1 的伪码一致。
fn quote_powershell(value: &str) -> String {
    let mut out = String::with_capacity(value.len() + 2);
    out.push('\'');
    for ch in value.chars() {
        if ch == '\'' {
            out.push_str("''");
        } else {
            out.push(ch);
        }
    }
    out.push('\'');
    out
}

/// CMD 双引号字符串（spec §4.2）。
///
/// 文件名本身不允许双引号，这里兜底**剔除**（不是转义、不是替换成别的字符）；
/// 其余字符原样保留（`%` `!` `^` `&` `|` 等元字符不转义）。
///
/// 逐字符单趟处理，与 spec §9.1 的伪码一致。
fn quote_cmd(value: &str) -> String {
    let mut out = String::with_capacity(value.len() + 2);
    out.push('"');
    for ch in value.chars() {
        if ch != '"' {
            out.push(ch);
        }
    }
    out.push('"');
    out
}

/// POSIX 双引号（spec §4.3）。
///
/// `"`、`\`、`$` 与反引号各前置**一个**反斜杠，其余字符原样保留。
///
/// **单趟**处理：从左到右遍历一次，插入的反斜杠不再参与转义。
/// 不能用「先替换 `\` 再替换其它」的多次替换写法，否则新插入的反斜杠会被二次转义。
fn quote_posix(value: &str) -> String {
    let mut out = String::with_capacity(value.len() + 2);
    out.push('"');
    for ch in value.chars() {
        if ch == '"' || ch == '\\' || ch == '$' || ch == '`' {
            out.push('\\');
        }
        out.push(ch);
    }
    out.push('"');
    out
}

/// 按 shell 生成一条重命名命令（spec §4）。
fn rename_command_for(from: &str, to: &str, shell: ShellKind) -> String {
    match shell {
        ShellKind::Powershell => {
            format!(
                "Rename-Item -LiteralPath {} -NewName {}",
                quote_powershell(from),
                quote_powershell(to)
            )
        }
        ShellKind::Cmd => format!("ren {} {}", quote_cmd(from), quote_cmd(to)),
        ShellKind::GitBash | ShellKind::MacosBash | ShellKind::LinuxBash => {
            // 三种 POSIX shell 的重命名命令逐字节相同（`--` 用来终止选项解析）
            format!("mv -- {} {}", quote_posix(from), quote_posix(to))
        }
    }
}

/// 生成重命名命令（spec §5）。
///
/// - 空计划返回**空串**（长度 0，不是 `"\n"`，不是 `" "`）；
/// - 按输入顺序逐条生成，不排序、不去重、不合并；
/// - 条与条之间用一个 LF（U+000A）连接，**末尾不追加换行**，结果不含 CR。
pub fn generate_rename_commands(pairs: &[RenamePair], shell: ShellKind) -> String {
    if pairs.is_empty() {
        return String::new();
    }
    let mut out = String::new();
    for (index, pair) in pairs.iter().enumerate() {
        if index > 0 {
            out.push('\n');
        }
        out.push_str(&rename_command_for(&pair.from, &pair.to, shell));
    }
    out
}

/// 生成回退命令（spec §7）。
///
/// 不另写一套生成器：把计划的 `from` / `to` 逐条互换后，交给同一个
/// [`generate_rename_commands`]。顺序不变，被转义的是互换后的 `from` / `to`。
pub fn generate_rollback_commands(pairs: &[RenamePair], shell: ShellKind) -> String {
    let swapped: Vec<RenamePair> = pairs
        .iter()
        .map(|pair| RenamePair {
            from: pair.to.clone(),
            to: pair.from.clone(),
        })
        .collect();
    generate_rename_commands(&swapped, shell)
}

/// 单纯的列文件名命令（spec §6.1，逐字固定）。
fn plain_list_command(shell: ShellKind) -> &'static str {
    match shell {
        ShellKind::Powershell => "Get-ChildItem -File -Name",
        ShellKind::Cmd => "dir /b /a-d",
        // -p 给目录加 /，再过滤掉目录行，只留文件名
        ShellKind::GitBash | ShellKind::MacosBash | ShellKind::LinuxBash => "ls -1p | grep -v '/$'",
    }
}

/// 打印的同时写入剪贴板的列文件名命令（spec §6.2，逐字固定）。
fn clipboard_list_command(shell: ShellKind) -> &'static str {
    match shell {
        // 先给变量赋值、再打印、最后写剪贴板
        ShellKind::Powershell => "$f = Get-ChildItem -File -Name; $f; $f | Set-Clipboard",
        // 第一条负责打印，第二条负责复制
        ShellKind::Cmd => "dir /b /a-d & dir /b /a-d | clip",
        // tee 同时写 stdout 和进程替换里的剪贴板程序
        ShellKind::GitBash => "ls -1p | grep -v '/$' | tee >(clip.exe)",
        ShellKind::MacosBash => "ls -1p | grep -v '/$' | tee >(pbcopy)",
        ShellKind::LinuxBash => "ls -1p | grep -v '/$' | tee >(xclip -selection clipboard)",
    }
}

/// 生成「列出当前文件夹所有文件名」的命令（spec §6）。
///
/// `clipboard` 为 `true` 时在打印的同时写入系统剪贴板。
///
/// 结果只有一行，不含 LF，末尾不追加换行。
pub fn generate_list_commands(shell: ShellKind, clipboard: bool) -> String {
    if clipboard {
        clipboard_list_command(shell).to_string()
    } else {
        plain_list_command(shell).to_string()
    }
}

/// 是否是三种 POSIX shell 之一（供外壳分组的纯枚举判断）。
pub fn is_posix_shell(shell: ShellKind) -> bool {
    shell.is_posix()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn pair(from: &str, to: &str) -> RenamePair {
        RenamePair {
            from: from.to_string(),
            to: to.to_string(),
        }
    }

    /// POSIX 转义必须**单趟**：插入的反斜杠不再参与转义。
    ///
    /// 用多次 `replace` 链（先替换 `\` 再替换其它）会让刚插入的反斜杠被二次转义，
    /// 这里锁死这个行为。
    #[test]
    fn posix_escape_is_single_pass() {
        assert_eq!(quote_posix("c\\d.txt"), "\"c\\\\d.txt\"");
        assert_eq!(quote_posix("b`x`"), "\"b\\`x\\`\"");
        assert_eq!(quote_posix("a$(x)"), "\"a\\$(x)\"");
        assert_eq!(quote_posix("e\"f"), "\"e\\\"f\"");
        // 末尾的反斜杠同样只被转义一次。
        assert_eq!(quote_posix("a\\"), "\"a\\\\\"");
    }

    /// PowerShell 单引号翻倍；CMD 剔除双引号。
    #[test]
    fn quotes_follow_shell_rules() {
        assert_eq!(quote_powershell("a'b"), "'a''b'");
        assert_eq!(quote_powershell("a'b'"), "'a''b'''");
        assert_eq!(quote_cmd("a\"b"), "\"ab\"");
        assert_eq!(quote_cmd("100%&x"), "\"100%&x\"");
    }

    /// 空计划返回空串；多条命令用 LF 连接、末尾不追加换行、结果不含 CR。
    #[test]
    fn rename_commands_join_with_lf_without_trailing_newline() {
        assert_eq!(generate_rename_commands(&[], ShellKind::Powershell), "");
        let pairs = vec![pair("a.txt", "b.txt"), pair("c d.txt", "e f.txt")];
        let command = generate_rename_commands(&pairs, ShellKind::Powershell);
        assert_eq!(
            command,
            "Rename-Item -LiteralPath 'a.txt' -NewName 'b.txt'\nRename-Item -LiteralPath 'c d.txt' -NewName 'e f.txt'"
        );
        assert!(!command.ends_with('\n'));
        assert!(!command.contains('\r'));
    }

    /// 三种 POSIX shell 的重命名命令逐字节相同。
    #[test]
    fn posix_shells_share_the_same_rename_command() {
        let pairs = vec![pair("a b.txt", "c d.txt")];
        let expected = "mv -- \"a b.txt\" \"c d.txt\"";
        for shell in [
            ShellKind::GitBash,
            ShellKind::MacosBash,
            ShellKind::LinuxBash,
        ] {
            assert_eq!(generate_rename_commands(&pairs, shell), expected);
        }
    }

    /// 回退命令 = from/to 互换后走同一个生成器。
    #[test]
    fn rollback_swaps_from_and_to() {
        let pairs = vec![pair("张三 作业.docx", "张三_01.docx")];
        assert_eq!(
            generate_rollback_commands(&pairs, ShellKind::LinuxBash),
            "mv -- \"张三_01.docx\" \"张三 作业.docx\""
        );
    }

    /// 列文件名命令只有一行、不含 LF。
    #[test]
    fn list_commands_are_single_line() {
        for shell in [
            ShellKind::Powershell,
            ShellKind::Cmd,
            ShellKind::GitBash,
            ShellKind::MacosBash,
            ShellKind::LinuxBash,
        ] {
            for clipboard in [false, true] {
                let command = generate_list_commands(shell, clipboard);
                assert!(!command.contains('\n'));
                assert!(!command.ends_with('\n'));
            }
        }
    }
}
