//! `fmn` 后半段命令的集成测试（真实文件 + 真实子进程）。
//!
//! 覆盖：文件清单、映射、计划、执行、撤销、校验、skill、补全、卸载。
//! 状态文件直接写 `workflow.json`（规格见 `spec/state-schema.md`），
//! 这样测试只依赖本批命令，不依赖其它命令的实现细节。

use std::fs;
use std::path::{Path, PathBuf};
use std::process::{Command, Output};
use std::sync::atomic::{AtomicUsize, Ordering};

use serde_json::{Value, json};

/// 临时目录计数器。
static COUNTER: AtomicUsize = AtomicUsize::new(0);

/// 临时目录的兜底根目录：系统临时目录被沙箱挡住时用 cargo 的 `target/tmp`。
fn temp_root() -> PathBuf {
    if let Some(dir) = option_env!("CARGO_TARGET_TMPDIR") {
        return PathBuf::from(dir);
    }
    std::env::current_dir()
        .map(|dir| dir.join("target").join("tmp"))
        .unwrap_or_else(|_| std::env::temp_dir())
}

/// 测试用的临时目录（退出时自动删除）。
struct TempDir {
    path: PathBuf,
}

impl TempDir {
    fn new(tag: &str) -> Self {
        let index = COUNTER.fetch_add(1, Ordering::SeqCst);
        let name = format!("fmn-cli-actions-{tag}-{}-{index}", std::process::id());
        for candidate in [std::env::temp_dir().join(&name), temp_root().join(&name)] {
            if fs::create_dir_all(&candidate).is_ok() {
                return Self { path: candidate };
            }
        }
        panic!("创建临时目录失败");
    }

    fn join(&self, name: &str) -> PathBuf {
        self.path.join(name)
    }

    fn text(&self, name: &str) -> String {
        fs::read_to_string(self.join(name)).unwrap_or_default()
    }
}

impl Drop for TempDir {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.path);
    }
}

/// 跑一次 `fmn`。
fn fmn(data_dir: &Path, args: &[&str]) -> Output {
    Command::new(env!("CARGO_BIN_EXE_fmn"))
        .arg("--data-dir")
        .arg(data_dir)
        .env("FORMATNAME_DATA_DIR", data_dir)
        .args(args)
        .output()
        .expect("运行 fmn 失败")
}

/// 跑一次 `fmn --json` 并解析信封。
fn fmn_json(data_dir: &Path, args: &[&str]) -> (Value, i32) {
    let output = fmn(
        data_dir,
        &["--json"]
            .iter()
            .copied()
            .chain(args.iter().copied())
            .collect::<Vec<_>>(),
    );
    let code = output.status.code().unwrap_or(-1);
    let text = String::from_utf8_lossy(&output.stdout).to_string();
    let value: Value = serde_json::from_str(&text)
        .unwrap_or_else(|error| panic!("输出不是合法 JSON（{error}）：{text}"));
    (value, code)
}

/// 写一份可用的状态（花名册 + 关键词 + 格式 + 文件清单，映射留空）。
fn write_state(data_dir: &Path, folder: &Path, entries: &[&str]) {
    fs::create_dir_all(data_dir).expect("创建数据目录");
    let state = json!({
        "step": 5,
        "rosterFingerprint": "a4187023:2",
        "roster": {
            "headers": ["姓名", "学号"],
            "rows": [["张三", "01"], ["李四", "02"]],
            "source": "csv",
        },
        "selectedKeywords": ["姓名"],
        "formatSegments": [
            { "id": "field-1", "kind": "field", "value": "姓名" },
        ],
        "fileSource": {
            "mode": "folder",
            "folderPath": folder.to_string_lossy(),
            "entries": entries,
        },
        "mappings": [],
        "version": 2,
        "revision": 1,
        "updatedAt": "2026-01-01T00:00:00Z",
    });
    fs::write(
        data_dir.join("workflow.json"),
        serde_json::to_string_pretty(&state).expect("序列化状态"),
    )
    .expect("写状态文件");
}

/// 工作目录里放两个待改名的文件。
fn make_work_dir(root: &TempDir) -> PathBuf {
    let folder = root.join("work");
    fs::create_dir_all(&folder).expect("创建工作目录");
    fs::write(folder.join("张三 作业.docx"), b"a").expect("写文件");
    fs::write(folder.join("李四 作业.docx"), b"b").expect("写文件");
    folder
}

/// 文件名清单（按自然序）。
fn names_in(folder: &Path) -> Vec<String> {
    let mut names: Vec<String> = fs::read_dir(folder)
        .expect("读目录")
        .flatten()
        .map(|entry| entry.file_name().to_string_lossy().to_string())
        .collect();
    names.sort();
    names
}

#[test]
fn files_paste_file_writes_state() {
    let root = TempDir::new("files");
    let data = root.join("data");
    fs::create_dir_all(&data).expect("创建数据目录");
    fs::write(root.join("list.txt"), "张三 作业.docx\n李四 作业.docx\n\n").expect("写清单");

    let output = fmn(
        &data,
        &[
            "files",
            "--paste-file",
            root.join("list.txt").to_str().unwrap(),
        ],
    );
    assert!(output.status.success(), "files 应当成功");

    let state: Value =
        serde_json::from_str(&fs::read_to_string(data.join("workflow.json")).expect("读状态文件"))
            .expect("状态文件是合法 JSON");
    assert_eq!(state["fileSource"]["mode"], "pasted-list");
    assert_eq!(state["fileSource"]["entries"][0], "张三 作业.docx");
    assert_eq!(state["fileSource"]["entries"].as_array().unwrap().len(), 2);
}

#[test]
fn files_requires_one_source() {
    let root = TempDir::new("files-none");
    let data = root.join("data");
    let output = fmn(&data, &["files"]);
    assert_eq!(output.status.code(), Some(2), "缺来源应当是用法错误");
}

#[test]
fn map_set_custom_and_list() {
    let root = TempDir::new("map");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    // 手动映射：行号 0 起始。
    let output = fmn(
        &data,
        &[
            "map",
            "--set",
            "张三 作业.docx=0",
            "--custom",
            "李四 作业.docx=自定义",
        ],
    );
    assert!(output.status.success(), "map 应当成功");

    let state: Value =
        serde_json::from_str(&fs::read_to_string(data.join("workflow.json")).expect("读状态文件"))
            .expect("状态文件是合法 JSON");
    let mappings = state["mappings"].as_array().expect("mappings 是数组");
    assert_eq!(mappings.len(), 2);
    // 输出按文件名自然排序：「张」在「李」之前。
    assert_eq!(mappings[0]["fileName"], "张三 作业.docx");
    assert_eq!(mappings[0]["rowIndex"], 0);
    assert_eq!(mappings[1]["fileName"], "李四 作业.docx");
    assert_eq!(mappings[1]["rowIndex"], -1);
    assert_eq!(mappings[1]["customName"], "自定义");

    // 取消映射。
    let output = fmn(&data, &["map", "--unmap", "张三 作业.docx"]);
    assert!(output.status.success());
    let state: Value =
        serde_json::from_str(&fs::read_to_string(data.join("workflow.json")).expect("读状态文件"))
            .expect("状态文件是合法 JSON");
    assert_eq!(state["mappings"].as_array().unwrap().len(), 1);
}

#[test]
fn map_rejects_unknown_file_and_bad_row() {
    let root = TempDir::new("map-bad");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    let output = fmn(&data, &["map", "--set", "不存在的文件=0"]);
    assert_eq!(output.status.code(), Some(7), "文件不在清单里应当是 7");

    let output = fmn(&data, &["map", "--set", "张三 作业.docx=abc"]);
    assert_eq!(output.status.code(), Some(2), "行号格式错应当是 2");

    let output = fmn(&data, &["map", "--set", "张三 作业.docx=99"]);
    assert_eq!(output.status.code(), Some(7), "行号越界应当是 7");
}

#[test]
fn map_rejects_path_traversal() {
    let root = TempDir::new("map-traversal");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    let output = fmn(&data, &["map", "--custom", "张三 作业.docx=../evil"]);
    assert_eq!(output.status.code(), Some(2), "路径穿越应当被拒绝");
}

#[test]
fn plan_reports_problems_with_exit_code_4() {
    let root = TempDir::new("plan-problems");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    let (value, code) = fmn_json(&data, &["plan"]);
    assert_eq!(code, 4, "计划含问题应当是 4");
    assert_eq!(value["ok"], json!(false));
    assert_eq!(value["error"]["code"], json!("PLAN_PROBLEMS"));
    let problems = value["error"]["details"]["problems"]
        .as_array()
        .expect("details 里有 problems");
    assert_eq!(problems.len(), 2);
    assert_eq!(problems[0]["code"], json!("UNMAPPED"));
    assert!(problems[0]["fileName"].is_string());
}

#[test]
fn plan_and_dry_run_do_not_touch_disk() {
    let root = TempDir::new("plan-ok");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    assert!(fmn(&data, &["map", "--auto"]).status.success());

    let before = names_in(&folder);
    let (value, code) = fmn_json(&data, &["plan"]);
    assert_eq!(code, 0, "映射齐了计划应当成功");
    let pairs = value["data"]["pairs"].as_array().expect("pairs 是数组");
    assert_eq!(pairs.len(), 2);
    assert_eq!(pairs[0]["from"], "张三 作业.docx");
    assert_eq!(pairs[0]["to"], "张三.docx");
    assert_eq!(value["data"]["duplicateCount"], json!(0));

    let (value, code) = fmn_json(&data, &["run", "--dry-run"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["dryRun"], json!(true));
    assert!(!value["data"]["commands"].as_str().unwrap_or("").is_empty());

    assert_eq!(names_in(&folder), before, "dry-run 不能改盘");
}

#[test]
fn run_yes_renames_and_undo_restores() {
    let root = TempDir::new("run-undo");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    assert!(fmn(&data, &["map", "--auto"]).status.success());

    let (value, code) = fmn_json(&data, &["run", "--yes"]);
    assert_eq!(code, 0, "执行应当成功：{}", value);
    assert_eq!(value["data"]["renamed"], json!(2));
    assert_eq!(value["data"]["failures"].as_array().unwrap().len(), 0);
    let manifest = value["data"]["manifestPath"]
        .as_str()
        .expect("有 manifest 路径")
        .to_string();
    assert!(Path::new(&manifest).is_file(), "manifest 应当存在");
    assert_eq!(
        names_in(&folder),
        vec!["张三.docx".to_string(), "李四.docx".to_string()]
    );

    // 改完盘之后状态里的清单要跟着改，`verify` 才不会误报。
    let (value, code) = fmn_json(&data, &["verify"]);
    assert_eq!(code, 0, "改名后应当仍然自洽：{}", value);

    let (value, code) = fmn_json(&data, &["undo", "--yes"]);
    assert_eq!(code, 0, "撤销应当成功：{}", value);
    assert_eq!(value["data"]["renamed"], json!(2));
    assert_eq!(
        names_in(&folder),
        vec!["张三 作业.docx".to_string(), "李四 作业.docx".to_string()]
    );

    let (value, code) = fmn_json(&data, &["verify"]);
    assert_eq!(code, 0, "撤销后应当仍然自洽：{}", value);
}

#[test]
fn plan_writes_json_report() {
    let root = TempDir::new("plan-report");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    let report = root.join("report.json");
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    assert!(fmn(&data, &["map", "--auto"]).status.success());
    let output = fmn(&data, &["plan", "--report", report.to_str().unwrap()]);
    assert!(output.status.success(), "导出报告应当成功");
    let text = fs::read_to_string(&report).expect("报告文件存在");
    let value: Value = serde_json::from_str(&text).expect("报告是合法 JSON");
    assert_eq!(value["pairs"].as_array().unwrap().len(), 2);
    assert_eq!(value["duplicateCount"], json!(0));
}

#[test]
fn undo_without_yes_does_not_touch_disk() {
    let root = TempDir::new("undo-dry");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    assert!(fmn(&data, &["map", "--auto"]).status.success());
    assert!(fmn(&data, &["run", "--yes"]).status.success());

    let before = names_in(&folder);
    let (value, code) = fmn_json(&data, &["undo", "--dry-run"]);
    assert_eq!(code, 0);
    assert_eq!(value["data"]["dryRun"], json!(true));
    assert_eq!(names_in(&folder), before, "演练不能改盘");
}

#[test]
fn verify_reports_inconsistent_state() {
    let root = TempDir::new("verify");
    let data = root.join("data");
    let folder = make_work_dir(&root);
    write_state(&data, &folder, &["张三 作业.docx", "李四 作业.docx"]);

    // 没映射：应当报未映射。
    let (value, code) = fmn_json(&data, &["verify"]);
    assert_eq!(code, 1, "不一致时退出码是 1");
    assert_eq!(value["data"]["consistent"], json!(false));
    let problems = value["data"]["problems"]
        .as_array()
        .expect("problems 是数组");
    assert!(
        problems
            .iter()
            .any(|item| item["code"] == json!("UNMAPPED"))
    );

    // 映射齐了、文件也在：应当通过。
    assert!(fmn(&data, &["map", "--auto"]).status.success());
    let (value, code) = fmn_json(&data, &["verify"]);
    assert_eq!(code, 0, "一致时退出码是 0：{}", value);
    assert_eq!(value["data"]["consistent"], json!(true));
}

#[test]
fn skill_show_prints_embedded_skill() {
    let root = TempDir::new("skill-show");
    let data = root.join("data");
    let output = fmn(&data, &["skill", "show"]);
    assert!(output.status.success());
    let text = String::from_utf8_lossy(&output.stdout).to_string();
    assert!(text.contains("name: fmn"), "应当输出内置 SKILL.md");
    assert!(text.contains("references/commands.md"));
}

#[test]
fn skill_install_copies_whole_directory() {
    let root = TempDir::new("skill-install");
    let data = root.join("data");
    let dest = root.join("skills");

    let output = fmn(
        &data,
        &["skill", "install", "--dest", dest.to_str().unwrap()],
    );
    assert!(output.status.success(), "安装应当成功");
    // `--dest` 是 skills 根目录，skill 装在 `<dest>/fmn/`。
    let skill_dir = dest.join("fmn");
    assert!(skill_dir.join("SKILL.md").is_file());
    assert!(skill_dir.join("references").join("commands.md").is_file());

    // 内容不同 → 需要 --force。
    fs::write(skill_dir.join("SKILL.md"), "改过了").expect("改文件");
    let output = fmn(
        &data,
        &["skill", "install", "--dest", dest.to_str().unwrap()],
    );
    assert_eq!(output.status.code(), Some(8), "内容不同应当要求 --force");

    let output = fmn(
        &data,
        &[
            "skill",
            "install",
            "--dest",
            dest.to_str().unwrap(),
            "--force",
        ],
    );
    assert!(output.status.success(), "--force 应当成功");
    assert!(skill_dir.join("SKILL.md").is_file());
    assert!(root.text("skills/fmn/SKILL.md").contains("name: fmn"));
}

#[test]
fn skill_doctor_passes_for_embedded_skill() {
    let root = TempDir::new("skill-doctor");
    let data = root.join("data");
    let (value, code) = fmn_json(&data, &["skill", "doctor"]);
    assert_eq!(code, 0, "内置 skill 应当通过校验：{}", value);
    assert_eq!(value["data"]["ok"], json!(true));
}

#[test]
fn completion_contains_every_command() {
    let root = TempDir::new("completion");
    let data = root.join("data");
    let commands = [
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
    ];
    for shell in ["bash", "zsh", "fish", "powershell"] {
        let output = fmn(&data, &["completion", shell]);
        assert!(output.status.success(), "{shell} 补全应当成功");
        let text = String::from_utf8_lossy(&output.stdout).to_string();
        assert!(!text.is_empty(), "{shell} 补全不能是空串");
        for command in commands {
            assert!(
                text.contains(command),
                "{shell} 补全里应当出现命令 {command}"
            );
        }
    }

    let output = fmn(&data, &["completion", "nope"]);
    assert_eq!(output.status.code(), Some(2), "未知 shell 应当是用法错误");
}

#[test]
fn uninstall_dry_run_keeps_everything() {
    let root = TempDir::new("uninstall");
    let data = root.join("data");
    let dest = root.join("skills");
    assert!(
        fmn(
            &data,
            &["skill", "install", "--dest", dest.to_str().unwrap()]
        )
        .status
        .success()
    );

    let output = fmn(&data, &["uninstall", "--dry-run"]);
    assert!(output.status.success());
    assert!(
        dest.join("fmn").join("SKILL.md").is_file(),
        "演练不能删文件"
    );
    assert!(data.join("workflow.json").is_file() || !data.join("workflow.json").exists());
}

#[test]
fn uninstall_yes_removes_installed_skill_only() {
    let root = TempDir::new("uninstall-yes");
    let data = root.join("data");
    let dest = root.join("skills");
    let keep = root.join("keep.txt");
    fs::write(&keep, "用户数据").expect("写文件");
    assert!(
        fmn(
            &data,
            &["skill", "install", "--dest", dest.to_str().unwrap()]
        )
        .status
        .success()
    );

    let output = fmn(&data, &["uninstall", "--yes"]);
    assert!(output.status.success());
    assert!(!dest.join("fmn").exists(), "应当删掉自己装的 skill");
    assert!(keep.is_file(), "不能删用户的文件");
}

#[test]
fn json_envelope_has_ok_data_and_meta() {
    let root = TempDir::new("envelope");
    let data = root.join("data");
    let (value, code) = fmn_json(&data, &["skill", "path"]);
    assert_eq!(code, 0);
    assert_eq!(value["ok"], json!(true));
    assert!(value["data"]["path"].is_string());
    assert!(value["meta"]["version"].is_string());
    assert!(value["meta"]["dataDir"].is_string());
}
