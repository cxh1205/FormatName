//! shell 命令生成一致性测试。
//!
//! 夹具：`spec/conformance/shell-commands.json`（20 个 case）。
//! 契约：`spec/shell-commands.md`（唯一权威）。
//!
//! 逐 case 比对命令文本，**逐字节相等**；不做 trim / 归一化 / 空白折叠，
//! 因此行尾有没有 LF、末尾有没有换行都能被测出来。
//! 断言处用 `// @case <id>` 标注，供 `scripts/check-parity.mjs` 统计 case 覆盖情况。
//!
//! 夹具 input 有三种形状：
//! - 重命名类 `{ shell, pairs }` → `generate_rename_commands`
//! - 列表类 `{ shell, clipboard }` → `generate_list_commands`
//! - 回退类 `{ shell, pairs }` → `generate_rollback_commands`（from/to 互换后生成）

use std::sync::OnceLock;

use formatname_core::shell::{
    RenamePair, ShellKind, generate_list_commands, generate_rename_commands,
    generate_rollback_commands,
};
use serde::Deserialize;

/// 夹具文件（编译期内联，运行时零文件 IO；与网页端读同一份 JSON）。
///
/// 路径 = `crates/core` + `/../../spec/conformance/shell-commands.json`，
/// 与 spec §10 约定的夹具位置一致。
const FIXTURE_JSON: &str = include_str!(concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../spec/conformance/shell-commands.json"
));

/// 本文件断言覆盖的 case id（与下面的测试函数一一对应）。
const COVERED_CASE_IDS: &[&str] = &[
    "shell-powershell-basic",
    "shell-powershell-quote",
    "shell-cmd-basic",
    "shell-cmd-quote",
    "shell-posix-basic",
    "shell-posix-escape",
    "shell-empty-plan",
    "shell-cjk-emoji",
    "shell-newline-join",
    "list-plain-powershell",
    "list-plain-cmd",
    "list-plain-git-bash",
    "list-plain-macos-bash",
    "list-plain-linux-bash",
    "list-clipboard-powershell",
    "list-clipboard-cmd",
    "list-clipboard-git-bash",
    "list-clipboard-macos-bash",
    "list-clipboard-linux-bash",
    "rollback-commands",
];

/// 夹具里的一条 case。
#[derive(Debug, Deserialize)]
struct Fixture {
    area: String,
    cases: Vec<Case>,
}

/// 一条 case。
#[derive(Debug, Deserialize)]
struct Case {
    id: String,
    input: Input,
    expected: Expected,
}

/// case 的输入：三种形状合流。
#[derive(Debug, Deserialize)]
struct Input {
    shell: ShellKind,
    /// 重命名类 / 回退类：改名对。
    #[serde(default)]
    pairs: Option<Vec<RenamePair>>,
    /// 列表类：是否在打印的同时写入剪贴板。
    #[serde(default)]
    clipboard: Option<bool>,
}

/// case 的期望输出：命令文本。
#[derive(Debug, Deserialize)]
struct Expected {
    command: String,
}

/// 读夹具（整份读一次）。
fn fixture() -> &'static Fixture {
    static FIXTURE: OnceLock<Fixture> = OnceLock::new();
    FIXTURE.get_or_init(|| {
        serde_json::from_str(FIXTURE_JSON).unwrap_or_else(|error| panic!("解析夹具失败：{error}"))
    })
}

/// 取夹具里的一条 case；缺 case 直接报错，避免断言静默跳过。
fn case(id: &str) -> &'static Case {
    fixture()
        .cases
        .iter()
        .find(|item| item.id == id)
        .unwrap_or_else(|| panic!("夹具里没有 case：{id}"))
}

/// 取改名对；夹具里没有就是数据错误。
fn pairs_of(id: &str) -> &'static [RenamePair] {
    case(id)
        .input
        .pairs
        .as_deref()
        .unwrap_or_else(|| panic!("夹具里缺少 pairs：{id}"))
}

/// 夹具 area 名。
#[test]
fn fixture_area_is_shell_commands() {
    assert_eq!(fixture().area, "shell-commands");
}

#[test]
fn shell_powershell_basic() {
    let item = case("shell-powershell-basic");
    // @case shell-powershell-basic
    assert_eq!(
        generate_rename_commands(pairs_of("shell-powershell-basic"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_powershell_quote() {
    let item = case("shell-powershell-quote");
    // @case shell-powershell-quote
    assert_eq!(
        generate_rename_commands(pairs_of("shell-powershell-quote"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_cmd_basic() {
    let item = case("shell-cmd-basic");
    // @case shell-cmd-basic
    assert_eq!(
        generate_rename_commands(pairs_of("shell-cmd-basic"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_cmd_quote() {
    let item = case("shell-cmd-quote");
    // @case shell-cmd-quote
    assert_eq!(
        generate_rename_commands(pairs_of("shell-cmd-quote"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_posix_basic() {
    let item = case("shell-posix-basic");
    // @case shell-posix-basic
    assert_eq!(
        generate_rename_commands(pairs_of("shell-posix-basic"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_posix_escape() {
    let item = case("shell-posix-escape");
    // @case shell-posix-escape
    assert_eq!(
        generate_rename_commands(pairs_of("shell-posix-escape"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_empty_plan() {
    let item = case("shell-empty-plan");
    // @case shell-empty-plan
    assert_eq!(
        generate_rename_commands(pairs_of("shell-empty-plan"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_cjk_emoji() {
    let item = case("shell-cjk-emoji");
    // @case shell-cjk-emoji
    assert_eq!(
        generate_rename_commands(pairs_of("shell-cjk-emoji"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn shell_newline_join() {
    let item = case("shell-newline-join");
    // @case shell-newline-join
    assert_eq!(
        generate_rename_commands(pairs_of("shell-newline-join"), item.input.shell),
        item.expected.command
    );
}

#[test]
fn list_plain_powershell() {
    let item = case("list-plain-powershell");
    // @case list-plain-powershell
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_plain_cmd() {
    let item = case("list-plain-cmd");
    // @case list-plain-cmd
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_plain_git_bash() {
    let item = case("list-plain-git-bash");
    // @case list-plain-git-bash
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_plain_macos_bash() {
    let item = case("list-plain-macos-bash");
    // @case list-plain-macos-bash
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_plain_linux_bash() {
    let item = case("list-plain-linux-bash");
    // @case list-plain-linux-bash
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_clipboard_powershell() {
    let item = case("list-clipboard-powershell");
    // @case list-clipboard-powershell
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_clipboard_cmd() {
    let item = case("list-clipboard-cmd");
    // @case list-clipboard-cmd
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_clipboard_git_bash() {
    let item = case("list-clipboard-git-bash");
    // @case list-clipboard-git-bash
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_clipboard_macos_bash() {
    let item = case("list-clipboard-macos-bash");
    // @case list-clipboard-macos-bash
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn list_clipboard_linux_bash() {
    let item = case("list-clipboard-linux-bash");
    // @case list-clipboard-linux-bash
    assert_eq!(
        generate_list_commands(item.input.shell, item.input.clipboard == Some(true)),
        item.expected.command
    );
}

#[test]
fn rollback_commands() {
    let item = case("rollback-commands");
    // @case rollback-commands
    assert_eq!(
        generate_rollback_commands(pairs_of("rollback-commands"), item.input.shell),
        item.expected.command
    );
}

/// 夹具里的每个 case 都有对应断言。
#[test]
fn every_fixture_case_is_covered() {
    let mut fixture_ids: Vec<&str> = fixture()
        .cases
        .iter()
        .map(|item| item.id.as_str())
        .collect();
    fixture_ids.sort_unstable();
    let mut covered: Vec<&str> = COVERED_CASE_IDS.to_vec();
    covered.sort_unstable();
    assert_eq!(fixture_ids, covered);
}
