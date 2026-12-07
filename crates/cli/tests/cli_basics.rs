//! `fmn` CLI 集成测试（`std::process::Command` 手写 harness）。
//!
//! 覆盖第一批命令：状态、诊断、安装版、配置，以及六步里的前三步
//! （花名册 / 关键词 / 格式）。每个用例都用 `--data-dir` 指向临时目录，
//! 不碰用户真实数据。

use std::path::{Path, PathBuf};
use std::process::{Command, Output};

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
        path.push(format!("fmn-cli-{tag}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&path);
        std::fs::create_dir_all(&path).expect("应当能创建临时目录");
        TempDir { path }
    }

    fn path(&self) -> &Path {
        &self.path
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
    let output = run(dir, args);
    let text = String::from_utf8_lossy(&output.stdout);
    let value: Value = serde_json::from_str(text.trim())
        .unwrap_or_else(|error| panic!("输出不是合法 JSON（{error}）：{text}"));
    (value, output.status.code().unwrap_or(-1))
}

/// 写一份 CSV 花名册。
fn write_roster(dir: &Path) -> PathBuf {
    let path = dir.join("roster.csv");
    std::fs::write(&path, "姓名,学号\n张三,2024001\n李四,2024002\n").expect("应当能写花名册");
    path
}

#[test]
fn 版本输出带包名() {
    let output = Command::new(env!("CARGO_BIN_EXE_fmn"))
        .arg("--version")
        .output()
        .expect("应当能运行 fmn");
    assert!(output.status.success());
    let text = String::from_utf8_lossy(&output.stdout);
    assert!(text.contains("fmn"), "版本输出应含 fmn：{text}");
}

#[test]
fn 状态命令返回信封与阻塞码() {
    let dir = TempDir::new("status");
    let (value, code) = run_json(dir.path(), &["status", "--json"]);
    assert_eq!(code, 0);
    assert_eq!(value["ok"], Value::Bool(true));
    assert_eq!(value["data"]["step"], Value::from(1));
    assert_eq!(value["data"]["blockReason"], Value::from("NO_ROSTER"));
    assert_eq!(value["data"]["canAdvance"], Value::Bool(false));
    assert!(
        value["data"]["nextCommand"]
            .as_str()
            .unwrap_or_default()
            .starts_with("fmn roster")
    );
    assert!(value["meta"]["dataDir"].is_string());
    assert!(value["meta"]["stateSource"].is_string());
}

#[test]
fn 状态命令的人类输出带进度前缀() {
    let dir = TempDir::new("status-human");
    let output = run(dir.path(), &["status"]);
    let text = String::from_utf8_lossy(&output.stdout);
    assert!(text.contains("(1/6-"), "应带 (n/6-步骤名) 前缀：{text}");
    // 阻塞文案来自码表，不是裸码。
    assert!(text.contains("还没有花名册"), "应给出码表文案：{text}");
    assert!(!text.contains("NO_ROSTER"), "不应把裸码甩给用户：{text}");
}

#[test]
fn 配置命令给出数据目录与状态文件() {
    let dir = TempDir::new("config");
    let (value, code) = run_json(dir.path(), &["config", "path", "--json"]);
    assert_eq!(code, 0);
    assert_eq!(
        value["data"]["dataDir"],
        Value::from(dir.path().to_string_lossy().to_string())
    );
    assert!(
        value["data"]["stateFile"]
            .as_str()
            .unwrap_or_default()
            .ends_with("workflow.json")
    );

    let (value, code) = run_json(dir.path(), &["config", "show", "--json"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["version"], Value::from(2));
    assert!(value["data"]["state"].is_object());
}

#[test]
fn 自检命令给出逐项结果() {
    let dir = TempDir::new("doctor");
    let (value, code) = run_json(dir.path(), &["doctor", "--json"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["ok"], Value::Bool(true));
    let checks = value["data"]["checks"].as_array().expect("checks 应是数组");
    assert!(checks.len() >= 6, "自检项应覆盖 6 项以上：{checks:?}");
    let names: Vec<&str> = checks
        .iter()
        .filter_map(|item| item["name"].as_str())
        .collect();
    assert!(names.contains(&"版本"));
    assert!(names.contains(&"状态文件"));
}

#[test]
fn 安装版命令给出探测结果() {
    let dir = TempDir::new("app");
    let (value, code) = run_json(dir.path(), &["app", "--json"]);
    assert_eq!(code, 0);
    assert!(value["data"]["detected"].is_boolean());
}

#[test]
fn 花名册命令导入后进入第二步() {
    let dir = TempDir::new("roster");
    let roster = write_roster(dir.path());
    let (value, code) = run_json(dir.path(), &["roster", roster.to_str().unwrap(), "--json"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["rows"], Value::from(2));
    assert_eq!(value["data"]["headers"][0], Value::from("姓名"));
    assert_eq!(value["data"]["step"], Value::from(2));

    // 状态里能看到第 2 步。
    let (value, code) = run_json(dir.path(), &["status", "--json"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["step"], Value::from(2));
    assert_eq!(value["data"]["roster"]["rows"], Value::from(2));
}

#[test]
fn 花名册命令缺文件时退出码为二() {
    let dir = TempDir::new("roster-usage");
    let output = run(dir.path(), &["roster"]);
    assert_eq!(output.status.code(), Some(2));
}

#[test]
fn 花名册命令找不到文件时退出码为七() {
    let dir = TempDir::new("roster-missing");
    let output = run(dir.path(), &["roster", "no-such-file.csv"]);
    assert_eq!(output.status.code(), Some(7));
}

#[test]
fn 关键词命令在缺花名册时阻塞() {
    let dir = TempDir::new("keywords-blocked");
    let output = run(dir.path(), &["keywords", "--suggest"]);
    assert_eq!(output.status.code(), Some(3));
}

#[test]
fn 关键词命令推荐与设置() {
    let dir = TempDir::new("keywords");
    let roster = write_roster(dir.path());
    run(dir.path(), &["roster", roster.to_str().unwrap()]);

    // `--suggest` 只输出推荐列名（逗号分隔）。
    let output = run(dir.path(), &["keywords", "--suggest"]);
    assert_eq!(output.status.code(), Some(0));
    let text = String::from_utf8_lossy(&output.stdout);
    assert_eq!(text.trim(), "学号,姓名");

    // `--explain` 逐列说明。
    let (value, code) = run_json(dir.path(), &["keywords", "--explain", "--json"]);
    assert_eq!(code, 0);
    let columns = value["data"]["columns"]
        .as_array()
        .expect("columns 应是数组");
    assert_eq!(columns.len(), 2);
    assert_eq!(columns[0]["header"], Value::from("姓名"));
    assert_eq!(columns[0]["recommended"], Value::Bool(true));

    // `--set` 未知列 → 退出码 2。
    let output = run(dir.path(), &["keywords", "--set", "不存在的列"]);
    assert_eq!(output.status.code(), Some(2));

    // `--set` 正常列 → 写盘。
    let (value, code) = run_json(dir.path(), &["keywords", "--set", "姓名,学号", "--json"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["keywords"][0], Value::from("姓名"));

    let (value, _) = run_json(dir.path(), &["status", "--json"]);
    assert_eq!(
        value["data"]["keywords"]["selected"][0],
        Value::from("姓名")
    );
}

#[test]
fn 关键词命令支持策略覆盖() {
    let dir = TempDir::new("keywords-policy");
    let roster = write_roster(dir.path());
    run(dir.path(), &["roster", roster.to_str().unwrap()]);

    // 学号是 7 位纯数字；把阈值调到 8 位后它会被跳过。
    let (value, code) = run_json(
        dir.path(),
        &[
            "keywords",
            "--suggest",
            "--policy",
            "shortNumericDigits=8",
            "--json",
        ],
    );
    assert_eq!(code, 0);
    assert_eq!(
        value["data"]["recommended"],
        Value::from(vec![Value::from("姓名")])
    );

    // 未知策略键 → 退出码 2。
    let output = run(dir.path(), &["keywords", "--policy", "nope=1"]);
    assert_eq!(output.status.code(), Some(2));
}

#[test]
fn 格式命令列出预设并设置模板() {
    let dir = TempDir::new("format");
    let roster = write_roster(dir.path());
    run(dir.path(), &["roster", roster.to_str().unwrap()]);
    run(dir.path(), &["keywords", "--set", "姓名,学号"]);

    // `--list` 不需要花名册也能列预设。
    let (value, code) = run_json(dir.path(), &["format", "--list", "--json"]);
    assert_eq!(code, 0);
    let presets = value["data"]["presets"]
        .as_array()
        .expect("presets 应是数组");
    let ids: Vec<&str> = presets
        .iter()
        .filter_map(|item| item["id"].as_str())
        .collect();
    assert_eq!(ids, vec!["all", "name_id", "id_name", "name", "id"]);

    // `--custom` 解析 `{字段}`。
    let (value, code) = run_json(
        dir.path(),
        &["format", "--custom", "{姓名}-{学号}", "--json"],
    );
    assert_eq!(code, 0);
    assert_eq!(value["data"]["format"], Value::from("{姓名}-{学号}"));

    let (value, _) = run_json(dir.path(), &["config", "show", "--json"]);
    let segments = value["data"]["state"]["formatSegments"]
        .as_array()
        .expect("formatSegments 应是数组");
    assert_eq!(segments.len(), 3);
    assert_eq!(segments[0]["kind"], Value::from("field"));
    assert_eq!(segments[0]["value"], Value::from("姓名"));
    assert_eq!(segments[1]["kind"], Value::from("separator"));
    assert_eq!(segments[1]["value"], Value::from("-"));

    // 未知字段 → 退出码 2。
    let output = run(dir.path(), &["format", "--custom", "{没有这个字段}"]);
    assert_eq!(output.status.code(), Some(2));

    // 未知预设 → 退出码 2。
    let output = run(dir.path(), &["format", "--preset", "nope"]);
    assert_eq!(output.status.code(), Some(2));
}

#[test]
fn 格式命令可以套用预设() {
    let dir = TempDir::new("format-preset");
    let roster = write_roster(dir.path());
    run(dir.path(), &["roster", roster.to_str().unwrap()]);
    run(dir.path(), &["keywords", "--set", "姓名,学号"]);

    let (value, code) = run_json(dir.path(), &["format", "--preset", "name_id", "--json"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["format"], Value::from("{姓名}_{学号}"));
}

#[test]
fn 三语输出可切换() {
    let dir = TempDir::new("lang");
    let output = run(dir.path(), &["status", "--lang", "en"]);
    let text = String::from_utf8_lossy(&output.stdout);
    assert!(text.contains("(1/6-"), "英文也应带进度前缀：{text}");

    let output = run(dir.path(), &["status", "--lang", "zh-TW"]);
    let text = String::from_utf8_lossy(&output.stdout);
    assert!(text.contains("(1/6-傳花名冊)"), "繁体中文步骤名：{text}");
}

#[test]
fn 静默模式不输出正文() {
    let dir = TempDir::new("quiet");
    let output = run(dir.path(), &["status", "--quiet"]);
    assert!(output.stdout.is_empty());
}
