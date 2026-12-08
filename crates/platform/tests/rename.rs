//! 重命名与撤销的集成测试（真实文件系统 + 临时目录）。

use std::env;
use std::ffi::OsString;
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::{Mutex, MutexGuard};
use std::time::SystemTime;

use formatname_core::types::{RenameFailureCode, RenamePair};
use formatname_platform::rename::{latest_manifest, read_manifest, rename_files, undo_rename};

/// 同一进程内操作环境变量要串行。
static ENV_LOCK: Mutex<()> = Mutex::new(());

/// 临时目录守卫：设置 `FORMATNAME_DATA_DIR`，退出时还原。
struct DataDirGuard {
    previous: Option<OsString>,
    _lock: MutexGuard<'static, ()>,
}

fn use_data_dir(dir: &Path) -> DataDirGuard {
    let lock = ENV_LOCK.lock().unwrap_or_else(|error| error.into_inner());
    let previous = env::var_os("FORMATNAME_DATA_DIR");
    // SAFETY: 本文件内所有改这个变量的地方都由 `ENV_LOCK` 串行保护。
    unsafe {
        env::set_var("FORMATNAME_DATA_DIR", dir);
    }
    DataDirGuard {
        previous,
        _lock: lock,
    }
}

impl Drop for DataDirGuard {
    fn drop(&mut self) {
        // SAFETY: 同上，`ENV_LOCK` 保证不会与其它测试并发。
        unsafe {
            match self.previous.take() {
                Some(value) => env::set_var("FORMATNAME_DATA_DIR", value),
                None => env::remove_var("FORMATNAME_DATA_DIR"),
            }
        }
    }
}

/// 临时目录的兜底根目录：系统临时目录被沙箱挡住时用 cargo 的 `target/tmp`。
fn temp_root() -> PathBuf {
    if let Some(dir) = option_env!("CARGO_TARGET_TMPDIR") {
        return PathBuf::from(dir);
    }
    std::env::current_dir()
        .map(|dir| dir.join("target").join("tmp"))
        .unwrap_or_else(|_| std::env::temp_dir())
}

/// 造一个唯一的临时目录。
fn temp_dir(tag: &str) -> PathBuf {
    let nanos = SystemTime::now()
        .duration_since(SystemTime::UNIX_EPOCH)
        .map(|value| value.as_nanos())
        .unwrap_or(0);
    let name = format!(
        "formatname-platform-rename-{tag}-{}-{nanos}",
        std::process::id()
    );
    for candidate in [std::env::temp_dir().join(&name), temp_root().join(&name)] {
        if fs::create_dir_all(&candidate).is_ok() {
            return candidate;
        }
    }
    panic!("创建临时目录失败");
}

/// 写一个文件（自动建父目录）。
fn write_file(path: &Path, content: &str) {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent).expect("创建父目录");
    }
    fs::write(path, content).expect("写文件");
}

/// 读文件内容。
fn read_file(path: &Path) -> String {
    fs::read_to_string(path).expect("读文件")
}

/// 造一条改名计划。
fn pair(from: &str, to: &str) -> RenamePair {
    RenamePair {
        from: from.to_string(),
        to: to.to_string(),
    }
}

#[test]
fn 两阶段改名并写_manifest() {
    let dir = temp_dir("rename");
    let data_dir = temp_dir("rename-data");
    let _guard = use_data_dir(&data_dir);
    write_file(&dir.join("a.txt"), "A");
    write_file(&dir.join("b.txt"), "B");

    let outcome = rename_files(
        &data_dir,
        &dir,
        &[pair("a.txt", "张三.txt"), pair("b.txt", "李四.txt")],
    )
    .expect("重命名");

    assert_eq!(outcome.renamed, 2);
    assert!(outcome.failures.is_empty());
    assert_eq!(read_file(&dir.join("张三.txt")), "A");
    assert_eq!(read_file(&dir.join("李四.txt")), "B");
    assert!(!dir.join("a.txt").exists());

    // manifest 写在数据目录里。
    let manifest_path = outcome.manifest_path.expect("写了 manifest");
    assert!(manifest_path.starts_with(&data_dir));
    assert!(
        manifest_path
            .file_name()
            .map(|name| name.to_string_lossy().starts_with("rename-manifest-"))
            .unwrap_or(false)
    );

    let manifest = read_manifest(&manifest_path).expect("读 manifest");
    assert_eq!(manifest.renamed, 2);
    assert_eq!(manifest.pairs.len(), 2);
    assert_eq!(manifest.pairs[0].from, "a.txt");
    assert_eq!(manifest.pairs[0].to, "张三.txt");
    assert!(!manifest.executed_at_iso.is_empty());

    // 没有残留的临时名。
    let leftovers: Vec<String> = fs::read_dir(&dir)
        .expect("读目录")
        .flatten()
        .map(|entry| entry.file_name().to_string_lossy().into_owned())
        .filter(|name| name.contains("fmn-tmp"))
        .collect();
    assert!(leftovers.is_empty(), "不该有临时名残留：{leftovers:?}");

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}

#[test]
fn 互换改名不会互相覆盖() {
    let dir = temp_dir("swap");
    let data_dir = temp_dir("swap-data");
    let _guard = use_data_dir(&data_dir);
    write_file(&dir.join("a.txt"), "A");
    write_file(&dir.join("b.txt"), "B");

    let outcome = rename_files(
        &data_dir,
        &dir,
        &[pair("a.txt", "b.txt"), pair("b.txt", "a.txt")],
    )
    .expect("互换改名");
    assert_eq!(outcome.renamed, 2);
    assert_eq!(read_file(&dir.join("b.txt")), "A");
    assert_eq!(read_file(&dir.join("a.txt")), "B");

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}

#[test]
fn 拒绝路径穿越() {
    let dir = temp_dir("traversal");
    let data_dir = temp_dir("traversal-data");
    let _guard = use_data_dir(&data_dir);
    write_file(&dir.join("a.txt"), "A");

    let outcome = rename_files(&data_dir, &dir, &[pair("a.txt", "../evil.txt")]).expect("执行");

    assert_eq!(outcome.renamed, 0);
    assert_eq!(outcome.failures.len(), 1);
    assert_eq!(outcome.failures[0].code, RenameFailureCode::InvalidName);
    assert!(dir.join("a.txt").exists(), "源文件必须还在");
    assert!(
        !dir.parent().unwrap().join("evil.txt").exists(),
        "不能写到目录外"
    );

    // 绝对路径与 `..` 同样拒绝。
    let outcome = rename_files(&data_dir, &dir, &[pair("a.txt", "sub/b.txt")]).expect("执行");
    assert_eq!(outcome.failures.len(), 1);
    assert_eq!(outcome.failures[0].code, RenameFailureCode::InvalidName);

    let outcome = rename_files(&data_dir, &dir, &[pair("a.txt", "..")]).expect("执行");
    assert_eq!(outcome.failures.len(), 1);
    assert_eq!(outcome.failures[0].code, RenameFailureCode::InvalidName);

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}

#[test]
fn 目标已存在不覆盖() {
    let dir = temp_dir("exists");
    let data_dir = temp_dir("exists-data");
    let _guard = use_data_dir(&data_dir);
    write_file(&dir.join("a.txt"), "A");
    write_file(&dir.join("b.txt"), "B");

    let outcome = rename_files(&data_dir, &dir, &[pair("a.txt", "b.txt")]).expect("执行");

    assert_eq!(outcome.renamed, 0);
    assert_eq!(outcome.failures.len(), 1);
    assert_eq!(outcome.failures[0].code, RenameFailureCode::TargetExists);
    assert_eq!(read_file(&dir.join("b.txt")), "B", "目标不能被覆盖");
    assert_eq!(read_file(&dir.join("a.txt")), "A", "源文件必须还在");

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}

#[test]
fn 源不存在记失败() {
    let dir = temp_dir("missing-source");
    let data_dir = temp_dir("missing-source-data");
    let _guard = use_data_dir(&data_dir);
    write_file(&dir.join("a.txt"), "A");

    let outcome = rename_files(&data_dir, &dir, &[pair("ghost.txt", "b.txt")]).expect("执行");

    assert_eq!(outcome.renamed, 0);
    assert_eq!(outcome.failures.len(), 1);
    assert_eq!(outcome.failures[0].code, RenameFailureCode::SourceNotFound);

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}

#[test]
fn 撤销还原文件() {
    let dir = temp_dir("undo");
    let data_dir = temp_dir("undo-data");
    let _guard = use_data_dir(&data_dir);
    write_file(&dir.join("a.txt"), "A");
    write_file(&dir.join("b.txt"), "B");

    let outcome = rename_files(&data_dir, &dir, &[pair("a.txt", "张三.txt")]).expect("重命名");
    assert_eq!(outcome.renamed, 1);

    // 默认找数据目录里最新的 manifest。
    let latest = latest_manifest(&data_dir).expect("有 manifest");
    assert_eq!(latest, outcome.manifest_path.expect("manifest 路径"));

    let undone = undo_rename(&data_dir, &dir, None).expect("撤销");
    assert_eq!(undone.renamed, 1);
    assert!(undone.failures.is_empty());
    assert_eq!(read_file(&dir.join("a.txt")), "A");
    assert!(!dir.join("张三.txt").exists());

    // 撤销不写新的 manifest（否则「最新 manifest」会变成撤销记录）。
    assert_eq!(latest_manifest(&data_dir), Some(latest));

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}

#[test]
fn 撤销时目标已存在则拒绝() {
    let dir = temp_dir("undo-conflict");
    let data_dir = temp_dir("undo-conflict-data");
    let _guard = use_data_dir(&data_dir);
    write_file(&dir.join("a.txt"), "A");

    let outcome = rename_files(&data_dir, &dir, &[pair("a.txt", "b.txt")]).expect("重命名");
    assert_eq!(outcome.renamed, 1);
    let manifest = outcome.manifest_path.expect("manifest 路径");

    // 原来的名字又被占用了。
    write_file(&dir.join("a.txt"), "占用");

    let undone = undo_rename(&data_dir, &dir, Some(&manifest)).expect("撤销");
    assert_eq!(undone.renamed, 0);
    assert_eq!(undone.failures.len(), 1);
    assert_eq!(undone.failures[0].code, RenameFailureCode::TargetExists);
    assert_eq!(read_file(&dir.join("a.txt")), "占用", "不能被覆盖");
    assert_eq!(read_file(&dir.join("b.txt")), "A", "改名结果必须还在");

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}

#[test]
fn 空计划不写盘() {
    let dir = temp_dir("empty");
    let data_dir = temp_dir("empty-data");
    let _guard = use_data_dir(&data_dir);

    let outcome = rename_files(&data_dir, &dir, &[]).expect("执行");
    assert_eq!(outcome.renamed, 0);
    assert!(outcome.failures.is_empty());
    assert!(outcome.manifest_path.is_none());

    fs::remove_dir_all(&dir).ok();
    fs::remove_dir_all(&data_dir).ok();
}
