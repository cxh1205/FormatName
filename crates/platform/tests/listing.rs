//! 列目录的集成测试（真实文件系统 + 临时目录）。

use std::fs;
use std::path::{Path, PathBuf};
use std::time::{Duration, SystemTime};

use formatname_platform::listing::{ListOptions, SortOrder, list_folder};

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
        "formatname-platform-listing-{tag}-{}-{nanos}",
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

/// 把文件的修改时间设成确定值。
fn set_mtime(path: &Path, seconds: u64) {
    let file = fs::OpenOptions::new()
        .write(true)
        .open(path)
        .expect("打开文件设置修改时间");
    let time = SystemTime::UNIX_EPOCH + Duration::from_secs(seconds);
    file.set_modified(time).expect("设置修改时间");
}

/// 取结果里的文件名列表。
fn names(entries: &[formatname_core::types::FileEntry]) -> Vec<String> {
    entries.iter().map(|entry| entry.name.clone()).collect()
}

#[test]
fn 只列文件并跳过隐藏项() {
    let dir = temp_dir("basic");
    write_file(&dir.join("a.txt"), "aaa");
    write_file(&dir.join("b.txt"), "bb");
    write_file(&dir.join(".hidden.txt"), "hidden");
    write_file(&dir.join("sub").join("nested.txt"), "nested");

    let options = ListOptions::default();
    let entries = list_folder(&dir, &options).expect("列目录");

    assert_eq!(names(&entries), vec!["a.txt", "b.txt"]);
    let a = entries
        .iter()
        .find(|entry| entry.name == "a.txt")
        .expect("有 a.txt");
    assert_eq!(a.size, Some(3));

    fs::remove_dir_all(&dir).ok();
}

#[test]
fn 递归列目录包含子目录文件() {
    let dir = temp_dir("recursive");
    write_file(&dir.join("a.txt"), "a");
    write_file(&dir.join("sub").join("nested.txt"), "nested");
    write_file(&dir.join("sub").join(".hidden.txt"), "hidden");

    let options = ListOptions {
        recursive: true,
        ..ListOptions::default()
    };
    let entries = list_folder(&dir, &options).expect("递归列目录");

    assert_eq!(names(&entries), vec!["a.txt", "nested.txt"]);

    fs::remove_dir_all(&dir).ok();
}

#[test]
fn include_与_exclude_按_glob_过滤() {
    let dir = temp_dir("glob");
    write_file(&dir.join("a.txt"), "a");
    write_file(&dir.join("b.txt"), "b");
    write_file(&dir.join("c.md"), "c");

    let options = ListOptions {
        include: vec!["*.txt".to_string()],
        ..ListOptions::default()
    };
    assert_eq!(
        names(&list_folder(&dir, &options).expect("include 过滤")),
        vec!["a.txt", "b.txt"]
    );

    let options = ListOptions {
        exclude: vec!["b*".to_string()],
        ..ListOptions::default()
    };
    assert_eq!(
        names(&list_folder(&dir, &options).expect("exclude 过滤")),
        vec!["a.txt", "c.md"]
    );

    // exclude 优先于 include。
    let options = ListOptions {
        include: vec!["*.txt".to_string()],
        exclude: vec!["a*".to_string()],
        ..ListOptions::default()
    };
    assert_eq!(
        names(&list_folder(&dir, &options).expect("exclude 优先")),
        vec!["b.txt"]
    );

    fs::remove_dir_all(&dir).ok();
}

#[test]
fn 非法_glob_报错() {
    let dir = temp_dir("bad-glob");
    write_file(&dir.join("a.txt"), "a");
    let options = ListOptions {
        include: vec!["[".to_string()],
        ..ListOptions::default()
    };
    assert!(list_folder(&dir, &options).is_err());
    fs::remove_dir_all(&dir).ok();
}

#[test]
fn 排序_自然序_文件名_大小_修改时间() {
    let dir = temp_dir("sort");
    write_file(&dir.join("file10.txt"), "0123456789");
    write_file(&dir.join("file2.txt"), "012");
    write_file(&dir.join("B.txt"), "0");

    // 自然序：file2 在 file10 前面。
    let options = ListOptions {
        sort: SortOrder::Natural,
        ..ListOptions::default()
    };
    assert_eq!(
        names(&list_folder(&dir, &options).expect("自然序")),
        vec!["B.txt", "file2.txt", "file10.txt"]
    );

    // 文件名序：大小写折叠后按字典序。
    let options = ListOptions {
        sort: SortOrder::Name,
        ..ListOptions::default()
    };
    assert_eq!(
        names(&list_folder(&dir, &options).expect("文件名序")),
        vec!["B.txt", "file10.txt", "file2.txt"]
    );

    // 大小序：最大的在前。
    let options = ListOptions {
        sort: SortOrder::Size,
        ..ListOptions::default()
    };
    assert_eq!(
        names(&list_folder(&dir, &options).expect("大小序")),
        vec!["file10.txt", "file2.txt", "B.txt"]
    );

    // 修改时间序：最近修改的在前。
    set_mtime(&dir.join("file10.txt"), 1_000);
    set_mtime(&dir.join("file2.txt"), 2_000);
    set_mtime(&dir.join("B.txt"), 3_000);
    let options = ListOptions {
        sort: SortOrder::Mtime,
        ..ListOptions::default()
    };
    assert_eq!(
        names(&list_folder(&dir, &options).expect("修改时间序")),
        vec!["B.txt", "file2.txt", "file10.txt"]
    );

    fs::remove_dir_all(&dir).ok();
}

#[test]
fn 排序方式解析() {
    assert_eq!(
        SortOrder::parse("natural").expect("natural"),
        SortOrder::Natural
    );
    assert_eq!(SortOrder::parse("name").expect("name"), SortOrder::Name);
    assert_eq!(SortOrder::parse("mtime").expect("mtime"), SortOrder::Mtime);
    assert_eq!(SortOrder::parse("size").expect("size"), SortOrder::Size);
    assert!(SortOrder::parse("bogus").is_err());
    assert_eq!(SortOrder::default(), SortOrder::Natural);
}

#[test]
fn 目录不存在时报错() {
    let dir = temp_dir("missing");
    let missing = dir.join("not-here");
    let error = list_folder(&missing, &ListOptions::default()).expect_err("应当报错");
    assert_eq!(error.code(), "NOT_FOUND");
    fs::remove_dir_all(&dir).ok();
}

#[test]
fn 探测已安装桌面版不会崩溃() {
    // 没装过就是 None；装过则字段要完整。
    if let Some(app) = formatname_platform::discovery::detect_app() {
        assert_eq!(app.name, "FormatName");
        assert!(!app.exe.as_os_str().is_empty());
        assert!(!app.source.is_empty());
    }
}
