//! `fmn` CLI 的端到端场景测试。
//!
//! 覆盖手册 §6.3 要求的关键路径：六步走通、dry-run 不改盘、`--yes` 改盘、
//! `undo` 还原、退出码、`--isolated` 与共享状态互不干扰、并发写锁。

use std::path::{Path, PathBuf};
use std::process::{Command, Output};

use formatname_core::shell::{default_shell_for, generate_rename_commands};
use formatname_core::types::RenamePair;
use formatname_platform::release_assets::current_os;
use serde_json::Value;

/// 临时目录（用例结束自动删掉）。
///
/// 用 `CARGO_TARGET_TMPDIR`（cargo 为集成测试准备的、位于工作区内的目录），
/// 不写系统临时目录：部分受限环境不允许进程在系统临时目录里建文件。
struct TempDir {
    path: PathBuf,
}

impl TempDir {
    fn new(tag: &str) -> Self {
        let mut path = PathBuf::from(env!("CARGO_TARGET_TMPDIR"));
        path.push(format!("fmn-e2e-{tag}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&path);
        std::fs::create_dir_all(&path).expect("应当能创建临时目录");
        TempDir { path }
    }

    fn join(&self, name: &str) -> PathBuf {
        self.path.join(name)
    }
}

impl Drop for TempDir {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.path);
    }
}

/// 跑一次 `fmn`（统一带 `--data-dir`）。
fn run(dir: &Path, args: &[&str]) -> Output {
    Command::new(env!("CARGO_BIN_EXE_fmn"))
        .arg("--data-dir")
        .arg(dir)
        .args(args)
        .output()
        .expect("应当能运行 fmn")
}

/// 跑一次并解析 JSON 信封。
fn run_json(dir: &Path, args: &[&str]) -> (Value, i32) {
    let output = Command::new(env!("CARGO_BIN_EXE_fmn"))
        .arg("--data-dir")
        .arg(dir)
        .arg("--json")
        .args(args)
        .output()
        .expect("应当能运行 fmn");
    let text = String::from_utf8_lossy(&output.stdout);
    let value: Value = serde_json::from_str(text.trim())
        .unwrap_or_else(|error| panic!("输出不是合法 JSON（{error}）：{text}"));
    (value, output.status.code().unwrap_or(-1))
}

/// 造一份带两份文件的作业目录。
fn make_workspace(tag: &str) -> (TempDir, PathBuf) {
    let dir = TempDir::new(tag);
    let files = dir.join("files");
    std::fs::create_dir_all(&files).expect("应当能建作业目录");
    std::fs::write(
        dir.join("roster.csv"),
        "姓名,学号\n张三,2024001\n李四,2024002\n",
    )
    .expect("应当能写花名册");
    std::fs::write(files.join("张三作业.docx"), "x").expect("应当能写文件");
    std::fs::write(files.join("李四作业.docx"), "x").expect("应当能写文件");
    (dir, files)
}

/// 走完前五步，返回数据目录与作业目录。
fn prepare(tag: &str) -> (TempDir, PathBuf, PathBuf) {
    let (dir, files) = make_workspace(tag);
    let data = dir.join("data");
    std::fs::create_dir_all(&data).expect("应当能建数据目录");
    let roster = dir.join("roster.csv");
    let roster_text = roster.to_string_lossy().to_string();
    let files_text = files.to_string_lossy().to_string();

    let (_, code) = run_json(&data, &["roster", &roster_text]);
    assert_eq!(code, 0, "导入花名册应当成功");
    let (_, code) = run_json(&data, &["keywords", "--set", "姓名,学号"]);
    assert_eq!(code, 0, "设置关键词应当成功");
    let (_, code) = run_json(&data, &["format", "--preset", "name_id"]);
    assert_eq!(code, 0, "设置格式应当成功");
    let (_, code) = run_json(&data, &["files", "--folder", &files_text]);
    assert_eq!(code, 0, "列出文件应当成功");
    let (_, code) = run_json(&data, &["map", "--auto"]);
    assert_eq!(code, 0, "自动映射应当成功");

    (dir, data, files)
}

/// 列出目录里的文件名（排序后）。
fn file_names(dir: &Path) -> Vec<String> {
    let mut names: Vec<String> = std::fs::read_dir(dir)
        .expect("应当能读目录")
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.file_name().to_string_lossy().to_string())
        .collect();
    names.sort();
    names
}

#[test]
fn 六步走通并生成计划() {
    let (_dir, data, _files) = prepare("six-step");
    let (value, code) = run_json(&data, &["plan"]);
    assert_eq!(code, 0, "计划应当成功");
    let pairs = value["data"]["pairs"].as_array().expect("应当有 pairs");
    assert_eq!(pairs.len(), 2, "应当有两条重命名");
    assert_eq!(pairs[0]["from"], "张三作业.docx");
    assert_eq!(pairs[0]["to"], "张三_2024001.docx");
}

#[test]
fn 演练不改盘() {
    let (_dir, data, files) = prepare("dry-run");
    let before = file_names(&files);

    let (value, code) = run_json(&data, &["run", "--dry-run"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["dryRun"], true);
    let commands = value["data"]["commands"].as_str().expect("应当有命令文本");
    // 命令按**当前系统的默认 shell** 生成（Windows 是 PowerShell，其余是 bash）。
    // 这里不用 `cfg!` 分支（rustfmt 在两个平台上的排版会不同，`cargo fmt --check` 会打架），
    // 而是直接用领域层算一遍默认 shell 的命令，再逐条比对。
    let shell = default_shell_for(current_os().expect("当前平台受支持"));
    for pair in [
        RenamePair {
            from: "张三作业.docx".to_string(),
            to: "张三_2024001.docx".to_string(),
        },
        RenamePair {
            from: "李四作业.docx".to_string(),
            to: "李四_2024002.docx".to_string(),
        },
    ] {
        let expected = generate_rename_commands(&[pair], shell);
        assert!(
            commands.contains(&expected),
            "命令应当用当前系统的默认 shell：{commands}"
        );
    }

    assert_eq!(file_names(&files), before, "演练不应改盘");
}

#[test]
fn 不带_yes_的执行也不改盘() {
    let (_dir, data, files) = prepare("no-yes");
    let before = file_names(&files);

    let (_, code) = run_json(&data, &["run"]);
    assert_eq!(code, 0);

    assert_eq!(file_names(&files), before, "不带 --yes 不应改盘");
}

#[test]
fn 执行改盘并可撤销() {
    let (_dir, data, files) = prepare("run-undo");
    let before = file_names(&files);

    let (value, code) = run_json(&data, &["run", "--yes"]);
    assert_eq!(code, 0, "执行应当成功：{value}");
    assert_eq!(value["data"]["renamed"], 2);

    let after = file_names(&files);
    assert!(after.contains(&"张三_2024001.docx".to_string()));
    assert!(after.contains(&"李四_2024002.docx".to_string()));

    let (value, code) = run_json(&data, &["undo", "--yes"]);
    assert_eq!(code, 0, "撤销应当成功：{value}");
    assert_eq!(value["data"]["renamed"], 2);

    assert_eq!(file_names(&files), before, "撤销后应当还原");
}

#[test]
fn 执行会写_manifest() {
    let (_dir, data, _files) = prepare("manifest");
    let (_, code) = run_json(&data, &["run", "--yes"]);
    assert_eq!(code, 0);

    let manifests: Vec<String> = std::fs::read_dir(&data)
        .expect("应当能读数据目录")
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.file_name().to_string_lossy().to_string())
        .filter(|name| name.starts_with("rename-manifest-") && name.ends_with(".json"))
        .collect();
    assert_eq!(manifests.len(), 1, "应当恰好写一份 manifest：{manifests:?}");
}

#[test]
fn 状态未就绪时退出码是三() {
    let dir = TempDir::new("blocked");
    let data = dir.join("data");
    std::fs::create_dir_all(&data).expect("应当能建数据目录");

    let (value, code) = run_json(&data, &["plan"]);
    assert_eq!(code, 3, "状态未就绪应当退出码 3");
    assert_eq!(value["ok"], false);
    assert_eq!(value["error"]["code"], "BLOCKED");
}

#[test]
fn 用法错误退出码是二() {
    let (dir, data, _files) = prepare("usage");
    let roster = dir.join("roster.csv");
    let roster_text = roster.to_string_lossy().to_string();
    let (_, code) = run_json(&data, &["roster", &roster_text]);
    assert_eq!(code, 0);

    let output = run(&data, &["keywords", "--set", "不存在的列"]);
    assert_eq!(output.status.code(), Some(2), "未知列应当退出码 2");
}

#[test]
fn 计划含问题退出码是四() {
    let (_dir, data, _files) = prepare("problems");
    // 把其中一个文件取消映射，制造未映射的问题。
    let (_, code) = run_json(&data, &["map", "--unmap", "张三作业.docx"]);
    assert_eq!(code, 0);

    let (value, code) = run_json(&data, &["plan"]);
    assert_eq!(code, 4, "计划含问题应当退出码 4");
    assert_eq!(value["error"]["code"], "PLAN_PROBLEMS");
}

#[test]
fn 校验通过与不通过() {
    let (_dir, data, _files) = prepare("verify");
    let (value, code) = run_json(&data, &["verify"]);
    assert_eq!(code, 0);
    assert!(
        value["data"]["problems"]
            .as_array()
            .expect("应当有 problems")
            .is_empty()
    );
}

#[test]
fn 独立状态与共享状态互不干扰() {
    let (dir, data, files) = prepare("isolated");
    let roster = dir.join("roster.csv");

    // 独立状态目录里重新导入同一份花名册。
    let isolated = dir.join("isolated");
    std::fs::create_dir_all(&isolated).expect("应当能建独立状态目录");
    let output = Command::new(env!("CARGO_BIN_EXE_fmn"))
        .arg("--isolated")
        .arg("--data-dir")
        .arg(&isolated)
        .arg("roster")
        .arg(&roster)
        .output()
        .expect("应当能运行 fmn");
    assert_eq!(output.status.code(), Some(0));

    // 共享状态里的步骤不该被独立状态影响。
    let (value, code) = run_json(&data, &["status"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["step"], 5, "共享状态应当仍在第 5 步");

    // 独立状态里是第 2 步（刚导入花名册）。
    let (value, code) = run_json(&isolated, &["status"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["step"], 2);

    // 两边互不影响：共享状态的文件列表还在。
    let (value, _) = run_json(&data, &["status"]);
    assert_eq!(value["data"]["files"]["count"], 2);
    let _ = files;
}

#[test]
fn 并发写状态时第二个被锁住() {
    let (_dir, data, _files) = prepare("lock");
    let lock = data.join(".lock");
    std::fs::write(&lock, "held").expect("应当能写锁文件");

    let output = run(&data, &["keywords", "--set", "姓名"]);
    let code = output.status.code().unwrap_or(-1);
    assert_eq!(code, 6, "锁住时应当退出码 6，实际 {code}");

    std::fs::remove_file(&lock).ok();
}

#[test]
fn 状态文件里带版本与修订号() {
    let (_dir, data, _files) = prepare("revision");
    let text = std::fs::read_to_string(data.join("workflow.json")).expect("应当能读状态文件");
    let value: Value = serde_json::from_str(&text).expect("状态文件应当是合法 JSON");
    assert_eq!(value["version"], 2);
    assert!(value["revision"].as_u64().expect("应当有 revision") >= 1);
    assert!(value["updatedAt"].as_str().expect("应当有 updatedAt").len() > 10);
}

#[test]
fn 三语输出都可用() {
    let (_dir, data, _files) = prepare("lang");
    for lang in ["zh-CN", "zh-TW", "en"] {
        let output = Command::new(env!("CARGO_BIN_EXE_fmn"))
            .arg("--data-dir")
            .arg(&data)
            .arg("--lang")
            .arg(lang)
            .arg("status")
            .output()
            .expect("应当能运行 fmn");
        assert_eq!(output.status.code(), Some(0), "{lang} 应当成功");
        assert!(!output.stdout.is_empty(), "{lang} 应当有输出");
    }
}

#[test]
fn 补全脚本包含全部命令名() {
    let dir = TempDir::new("completion");
    let data = dir.join("data");
    std::fs::create_dir_all(&data).expect("应当能建数据目录");

    for shell in ["bash", "zsh", "fish", "powershell"] {
        let output = run(&data, &["completion", shell]);
        assert_eq!(output.status.code(), Some(0), "{shell} 补全应当成功");
        let text = String::from_utf8_lossy(&output.stdout);
        for command in [
            "status",
            "doctor",
            "app",
            "config",
            "roster",
            "keywords",
            "format",
            "files",
            "map",
            "plan",
            "run",
            "undo",
            "verify",
            "skill",
            "completion",
            "uninstall",
        ] {
            assert!(text.contains(command), "{shell} 补全里应当有 {command}");
        }
    }
}

#[test]
fn skill_安装后可校验() {
    let dir = TempDir::new("skill");
    let data = dir.join("data");
    let dest = dir.join("skills");
    std::fs::create_dir_all(&data).expect("应当能建数据目录");

    let (value, code) = run_json(
        &data,
        &[
            "skill",
            "install",
            "--agent",
            "generic",
            "--dest",
            &dest.to_string_lossy(),
        ],
    );
    assert_eq!(code, 0, "安装 skill 应当成功：{value}");
    assert!(
        dest.join("fmn").join("SKILL.md").exists(),
        "应当装出 SKILL.md"
    );

    let (value, code) = run_json(&data, &["skill", "doctor"]);
    assert_eq!(code, 0, "校验 skill 应当通过：{value}");
}

#[test]
fn 卸载演练不删任何东西() {
    let (_dir, data, _files) = prepare("uninstall");
    let before: Vec<String> = std::fs::read_dir(&data)
        .expect("应当能读数据目录")
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.file_name().to_string_lossy().to_string())
        .collect();

    let (_, code) = run_json(&data, &["uninstall", "--dry-run"]);
    assert_eq!(code, 0);

    let after: Vec<String> = std::fs::read_dir(&data)
        .expect("应当能读数据目录")
        .filter_map(|entry| entry.ok())
        .map(|entry| entry.file_name().to_string_lossy().to_string())
        .collect();
    assert_eq!(before.len(), after.len(), "演练不应删除任何文件");
}
