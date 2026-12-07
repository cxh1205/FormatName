//! 重命名计划（规范见 `spec/naming-and-plan.md` §5–§8）。
//!
//! 与 `packages/core-ts/src/renamePlan.ts` 同构，两端必须逐字一致：
//! - 「是否等于原名」用**完全相等**（区分大小写）；
//! - 「是否占用」用**小写**比较（`str::to_lowercase()`，等价于 TS 的 `toLowerCase()`）；
//! - 冲突是「目标名集合」的性质，先于策略判定；策略只影响冲突的处理方式；
//! - `pairs` 与 `problems` 都按 `entries` 顺序。
//!
//! 纯逻辑：零文件 IO、零平台 API、零文案（问题项只给 `code` + `fileName`）。

use std::collections::{HashMap, HashSet};

use crate::naming::{build_new_name, row_values, sanitize_file_name, with_extension};
use crate::text::trim_whitespace;
use crate::types::{
    ConflictPolicy, FormatSegment, MappingPair, PlanProblem, PlanProblemCode, RenamePair,
    RosterData,
};

/// 一个文件的最终目标名。`duplicate_index` 为 0 表示没有因重名被编号。
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AssignedTarget {
    pub file_name: String,
    /// 未映射或生成不出名字时为空串。
    pub target: String,
    /// 未编号时的原始目标名。
    pub raw_target: String,
    pub duplicate_index: usize,
}

/// 计划结果。`targets` 与 `entries` 一一对应，供界面展示用。
#[derive(Debug, Clone, PartialEq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenamePlanResult {
    /// 按 `entries` 顺序。
    pub pairs: Vec<RenamePair>,
    /// 按 `entries` 顺序。
    pub problems: Vec<PlanProblem>,
    /// 因重名或撞名被自动编号的文件数（`suffix` 模式专有）。
    pub duplicate_count: usize,
    /// 与 `entries` 一一对应的目标名分配结果。
    pub targets: Vec<AssignedTarget>,
}

/// 在扩展名前面插入 `(n)`：`张三.docx` → `张三(1).docx`。
///
/// 编号永远插在**最后一个点之前**；`dot <= 0` 时接在末尾。
pub fn add_duplicate_suffix(target: &str, index: usize) -> String {
    match target.rfind('.') {
        Some(0) | None => format!("{target}({index})"),
        Some(dot) => format!("{}({}){}", &target[..dot], index, &target[dot..]),
    }
}

/// 算出一个文件的目标名（未编号、未去冲突）。返回空串表示「生成不出名字」。
///
/// 判定顺序：未映射 → 自定义名（trim 后非空）→ 按行号生成。
pub fn planned_target(
    file_name: &str,
    mapping: Option<&MappingPair>,
    roster: Option<&RosterData>,
    segments: &[FormatSegment],
) -> String {
    let Some(mapping) = mapping else {
        return String::new();
    };

    // 自定义名优先（存在且 trim 后非空；trim 后为空视为没有自定义名）。
    let custom_name = mapping
        .custom_name
        .as_deref()
        .filter(|name| !trim_whitespace(name).is_empty());
    if let Some(custom_name) = custom_name {
        let base = sanitize_file_name(custom_name);
        return if base.is_empty() {
            String::new()
        } else {
            with_extension(&base, file_name)
        };
    }

    let Some(roster) = roster else {
        return String::new();
    };
    if mapping.row_index < 0 {
        return String::new();
    }
    let Some(row) = roster.rows.get(mapping.row_index as usize) else {
        return String::new();
    };
    let base = build_new_name(segments, &row_values(&roster.headers, row));
    if base.is_empty() {
        String::new()
    } else {
        with_extension(&base, file_name)
    }
}

/// 给每个文件分配最终目标名。
///
/// 顺序按 `entries` 的原始顺序：
/// - 先占住「不改名」的文件名（未映射、生成不出名字、或目标名与原名相同）；
/// - 再按顺序分配目标名，被占用就追加 `(1)`、`(2)`，直到找到空闲名字。
pub fn assign_target_names(
    entries: &[String],
    mappings: &[MappingPair],
    roster: Option<&RosterData>,
    segments: &[FormatSegment],
) -> Vec<AssignedTarget> {
    // `fileName → mapping` 表；出现重复 `fileName` 时以**最后一条**为准。
    let mut mapping_map: HashMap<String, &MappingPair> = HashMap::new();
    for mapping in mappings {
        mapping_map.insert(mapping.file_name.clone(), mapping);
    }

    // 每个文件的原始目标名。
    let mut raw_targets: HashMap<String, String> = HashMap::new();
    for file_name in entries {
        let raw = planned_target(
            file_name,
            mapping_map.get(file_name).copied(),
            roster,
            segments,
        );
        raw_targets.insert(file_name.clone(), raw);
    }

    // 不改名的文件先占住自己的名字（别人不能用）。
    let mut occupied: HashSet<String> = HashSet::new();
    for file_name in entries {
        let target = raw_targets.get(file_name).map(String::as_str).unwrap_or("");
        if target.is_empty() || target == file_name {
            occupied.insert(file_name.to_lowercase());
        }
    }

    // 再按顺序分配目标名。
    let mut assigned: HashMap<String, AssignedTarget> = HashMap::new();
    for file_name in entries {
        let base = raw_targets.get(file_name).cloned().unwrap_or_default();
        if base.is_empty() || base == *file_name {
            assigned.insert(
                file_name.clone(),
                AssignedTarget {
                    file_name: file_name.clone(),
                    target: base.clone(),
                    raw_target: base,
                    duplicate_index: 0,
                },
            );
            continue;
        }

        let mut suffix = 0usize;
        let mut candidate = base.clone();
        // 第二个同名的文件从 (1) 开始编号，而不是 (2)；编号对象始终是原始目标。
        while occupied.contains(&candidate.to_lowercase()) {
            suffix += 1;
            candidate = add_duplicate_suffix(&base, suffix);
        }
        occupied.insert(candidate.to_lowercase());
        assigned.insert(
            file_name.clone(),
            AssignedTarget {
                file_name: file_name.clone(),
                target: candidate,
                raw_target: base,
                duplicate_index: suffix,
            },
        );
    }

    entries
        .iter()
        .map(|file_name| {
            assigned
                .get(file_name)
                .cloned()
                .unwrap_or_else(|| AssignedTarget {
                    file_name: file_name.clone(),
                    target: String::new(),
                    raw_target: String::new(),
                    duplicate_index: 0,
                })
        })
        .collect()
}

/// 判定哪些文件冲突（规范 §8.2）。
///
/// - 占位名集合 = 所有「不改名」文件的原名小写形式；
/// - 期望名键 = 待改名文件的目标名小写形式；
/// - 撞上占位名，或同一期望名键被 ≥ 2 个待改名文件共享，都算冲突。
fn detect_conflicts(entries: &[String], raw_targets: &HashMap<String, String>) -> HashSet<String> {
    let mut placeholders: HashSet<String> = HashSet::new();
    let mut expected: HashMap<String, Vec<String>> = HashMap::new();
    for file_name in entries {
        let target = raw_targets.get(file_name).map(String::as_str).unwrap_or("");
        if target.is_empty() || target == file_name {
            placeholders.insert(file_name.to_lowercase());
            continue;
        }
        expected
            .entry(target.to_lowercase())
            .or_default()
            .push(file_name.clone());
    }

    let mut conflicts: HashSet<String> = HashSet::new();
    for (key, files) in expected {
        if placeholders.contains(&key) || files.len() > 1 {
            for file_name in files {
                conflicts.insert(file_name);
            }
        }
    }
    conflicts
}

/// 生成执行计划。
///
/// - 未映射 / 生成不出名字 → 问题列表（`UNMAPPED` / `EMPTY_TARGET`）；
/// - 目标名与原名完全相同 → 不算改动；
/// - 重名与撞名 → 按 `on_conflict` 处理（默认编号，其次跳过，最后整批阻断）。
pub fn build_rename_plan(
    entries: &[String],
    mappings: &[MappingPair],
    roster: Option<&RosterData>,
    segments: &[FormatSegment],
    on_conflict: ConflictPolicy,
) -> RenamePlanResult {
    let mapping_set: HashSet<&str> = mappings
        .iter()
        .map(|mapping| mapping.file_name.as_str())
        .collect();
    let assigned = assign_target_names(entries, mappings, roster, segments);

    let mut raw_targets: HashMap<String, String> = HashMap::new();
    for item in &assigned {
        raw_targets.insert(item.file_name.clone(), item.raw_target.clone());
    }
    let conflicts = detect_conflicts(entries, &raw_targets);

    let mut problems: Vec<PlanProblem> = Vec::new();
    let mut pairs: Vec<RenamePair> = Vec::new();

    for item in &assigned {
        if !mapping_set.contains(item.file_name.as_str()) {
            problems.push(PlanProblem {
                code: PlanProblemCode::Unmapped,
                file_name: Some(item.file_name.clone()),
            });
            continue;
        }
        if item.raw_target.is_empty() {
            problems.push(PlanProblem {
                code: PlanProblemCode::EmptyTarget,
                file_name: Some(item.file_name.clone()),
            });
            continue;
        }
        if conflicts.contains(&item.file_name) {
            match on_conflict {
                ConflictPolicy::Skip => {
                    problems.push(PlanProblem {
                        code: PlanProblemCode::ConflictSkipped,
                        file_name: Some(item.file_name.clone()),
                    });
                    continue;
                }
                ConflictPolicy::Fail => {
                    problems.push(PlanProblem {
                        code: PlanProblemCode::ConflictBlocked,
                        file_name: Some(item.file_name.clone()),
                    });
                    continue;
                }
                ConflictPolicy::Suffix => {
                    // 按分配结果改名（可能带编号）。
                    if item.target != item.file_name {
                        pairs.push(RenamePair {
                            from: item.file_name.clone(),
                            to: item.target.clone(),
                        });
                    }
                    continue;
                }
            }
        }
        // 不冲突的文件：`suffix` 用分配结果，其余策略用原始目标名（不编号）。
        let target = match on_conflict {
            ConflictPolicy::Suffix => item.target.clone(),
            ConflictPolicy::Skip | ConflictPolicy::Fail => item.raw_target.clone(),
        };
        if target == item.file_name {
            continue;
        }
        pairs.push(RenamePair {
            from: item.file_name.clone(),
            to: target,
        });
    }

    if on_conflict == ConflictPolicy::Fail {
        // 整批阻断：本来不冲突的文件也不改名。
        return RenamePlanResult {
            pairs: Vec::new(),
            problems,
            duplicate_count: 0,
            targets: assigned,
        };
    }

    let duplicate_count = if on_conflict == ConflictPolicy::Suffix {
        assigned
            .iter()
            .filter(|item| item.duplicate_index > 0)
            .count()
    } else {
        0
    };

    RenamePlanResult {
        pairs,
        problems,
        duplicate_count,
        targets: assigned,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn duplicate_suffix_goes_before_the_last_dot() {
        assert_eq!(add_duplicate_suffix("张三.docx", 1), "张三(1).docx");
        assert_eq!(add_duplicate_suffix("张三", 1), "张三(1)");
        assert_eq!(add_duplicate_suffix("a.b.c", 2), "a.b(2).c");
        assert_eq!(add_duplicate_suffix(".gitignore", 1), ".gitignore(1)");
    }
}
