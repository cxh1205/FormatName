/**
 * 全部数据契约。
 *
 * 这是领域核心（packages/core-ts 与 crates/core）共用的类型定义：
 * 任何模块要加字段，先改这里，再改两端实现。
 * 核心只产出**码**，不产出文案；文案由外壳按 spec/messages/*.json 映射。
 */

/** 操作系统类型。三平台统一，命令语法与默认 shell 都按它分派。 */
export type OSKind = 'windows' | 'macos' | 'linux'

/** 六步工作流的步骤序号。状态机不可绕过，第 5 步完成映射确认才能进第 6 步。 */
export type StepIndex = 1 | 2 | 3 | 4 | 5 | 6

/** 单步的展示元信息，供 StepIndicator 与外壳共用。 */
export interface StepMeta {
  index: StepIndex
  /** 步骤名，显示在圆点下方。 */
  title: string
  /** 一句话说明这一步要用户做什么。 */
  hint: string
}

/** 六个步骤的静态定义。顺序即流程顺序。 */
export const STEPS: readonly StepMeta[] = [
  { index: 1, title: '传花名册', hint: '上传表格或粘贴花名册，确认表头' },
  { index: 2, title: '选关键词', hint: '查看列统计，按推荐策略勾选参与匹配的列' },
  { index: 3, title: '排新格式', hint: '拖拽编排命名格式，分隔符是独立元素' },
  { index: 4, title: '列文件名', hint: '确认要重命名的文件' },
  { index: 5, title: '对新旧名', hint: '把每个文件对应到学生，核对新旧名称' },
  { index: 6, title: '改文件名', hint: '执行重命名，或复制终端命令' },
]

/** 花名册来源。xlsx 走表格解析器，csv 走文本解析器，粘贴走 HTML / 纯文本。 */
export type RosterSource = 'xlsx' | 'csv' | 'clipboard-html' | 'clipboard-text'

/** 解析后的花名册。表头是否计入由解析方决定，rows 中不含表头。 */
export interface RosterData {
  headers: string[]
  rows: string[][]
  source: RosterSource
}

/** 格式编排中的一段：字段引用或分隔符。 */
export interface FormatSegment {
  id: string
  kind: 'field' | 'separator'
  value: string
}

/** 第 4 步的两种输入形态。Web 只能粘贴，桌面可以选目录。 */
export type FileSourceMode = 'pasted-list' | 'folder'

/** 第 4 步的输入状态：Web 和桌面共用同一个结构。 */
export interface FileSourceState {
  mode: FileSourceMode
  /** Web 端粘贴的文件名列表原文。 */
  pastedText?: string
  /** 桌面端选择的文件夹路径。 */
  folderPath?: string
  /** 解析后的文件名列表（不含路径）。 */
  entries: string[]
}

/** Rust 侧 list_files 的返回项。Web 端由用户粘贴时只有 name。 */
export interface FileEntry {
  name: string
  /** 字节数，桌面端才有。 */
  size?: number
}

/** 一条映射。rowIndex 为 -1 表示自定义名称。 */
export interface MappingPair {
  fileName: string
  rowIndex: number
  customName?: string
}

/** 工作流状态：持久化的核心。桌面写 workflow.json，Web 写 localStorage。 */
export interface WorkflowState {
  step: StepIndex
  /** 花名册内容的哈希，用于判断是否被替换。 */
  rosterFingerprint: string
  roster: RosterData | null
  selectedKeywords: string[]
  formatSegments: FormatSegment[]
  fileSource: FileSourceState
  mappings: MappingPair[]
  version: number
  /** 状态版本号（单调递增），用于并发写入检测。 */
  revision: number
  /** 最近一次写入时间（ISO 8601）。 */
  updatedAt: string
}

/** 持久化结构版本。字段不兼容时据此迁移或丢弃旧状态。 */
export const STATE_SCHEMA_VERSION = 2

/** 列的统计结果，第 2 步的统计卡片与默认勾选依赖它。 */
export interface RosterColumnStats {
  /** 列下标。 */
  index: number
  header: string
  /** 非空单元格数。 */
  nonEmpty: number
  /** 去重后的取值数量。 */
  unique: number
  /** 重复取值形成的组数（出现次数 ≥ 2 的不同取值数）。 */
  duplicateGroups: number
  /** 非空率，0–1。 */
  nonEmptyRate: number
  /** 非空值是否全部为纯数字。 */
  allNumeric: boolean
  /** 纯数字列的最大位数；非纯数字列为 0。 */
  maxDigits: number
  /** 非空值中最长的码点数（Unicode 码点，不是 UTF-16 单元）。 */
  maxLength: number
}

/** 关键词推荐的阈值与开关。未来要调整推荐规则只改这里，不改架构。 */
export interface KeywordPolicy {
  /** 纯数字且位数不超过该值的列不推荐。默认 3。 */
  shortNumericDigits: number
  /** 最长取值超过该码点数的列不推荐。默认 24。 */
  longTextLimit: number
  /** 推荐列数上限；null 表示不限制。默认 null。 */
  maxColumns: number | null
  /** 是否把有重复值的列也追加进推荐。默认 false。 */
  includeDuplicateColumns: boolean
  /** 推荐列的编号方式：按类别优先级或按列质量。默认 priority。 */
  numbering: 'priority' | 'quality'
}

/** 关键词推荐的结论码。文案见 spec/messages/*.json 的 reason 段。 */
export type KeywordReasonCode = 'RECOMMENDED' | 'FALLBACK_UNIQUE' | 'NONE'

/** 列被跳过的原因码。文案见 spec/messages/*.json 的 skip 段。 */
export type KeywordSkipReasonCode = 'SERIAL' | 'SHORT_NUMERIC' | 'DATE' | 'LONG_TEXT' | 'EMPTY'

/** 关键词推荐结果。 */
export interface KeywordRecommendation {
  /** 推荐的列名，按优先级排列。 */
  headers: string[]
  /** 结论码。 */
  reasonCode: KeywordReasonCode
  /** 恒等于 headers.length。 */
  count: number
  /** 被跳过的列与原因码。 */
  skipped: Array<{ header: string; reasonCode: KeywordSkipReasonCode }>
  /** 最终生效的策略（已补齐默认值）。 */
  policy: KeywordPolicy
}

/** 第 5 步中单个文件的匹配状态。 */
export type MatchStatus = 'matched' | 'unmatched' | 'duplicate'

/** 文件名匹配的单条结果。 */
export interface MatchResult {
  fileName: string
  /** 命中的花名册行号；-1 表示未命中。候选中第一个作为「建议值」。 */
  rowIndex: number
  status: MatchStatus
  /** 同分候选行。status 为 duplicate 时说明这些行无法区分。 */
  candidateRows: number[]
  /** 命中时用到的关键词列名，按优先级排列。 */
  matchedKeywords: string[]
  /** 命中时按格式编排生成的新文件名。 */
  newName?: string
}

/** 格式编排的可用字段，value 是花名册列名。 */
export interface FormatFieldOption {
  header: string
  /** 该列在已选关键词中的优先级，越小越优先。 */
  priority: number
}

/** 重命名的单条动作。 */
export interface RenamePair {
  from: string
  to: string
}

/** 重名冲突的处理策略。默认 suffix（沿用现状行为）。 */
export type ConflictPolicy = 'suffix' | 'skip' | 'fail'

/** 重命名计划里的问题码。文案见 spec/messages/*.json 的 problem 段。 */
export type PlanProblemCode = 'UNMAPPED' | 'EMPTY_TARGET' | 'CONFLICT_SKIPPED' | 'CONFLICT_BLOCKED'

/** 计划中的一个问题。 */
export interface PlanProblem {
  code: PlanProblemCode
  /** 相关文件名（若有）。 */
  fileName?: string
}

/** 一次重命名计划。Web 端用它生成命令，桌面端用它执行。 */
export interface RenamePlan {
  pairs: RenamePair[]
}

/** 单条重命名失败的原因码。文案见 spec/messages/*.json 的 failure 段。 */
export type RenameFailureCode =
  | 'SOURCE_NOT_FOUND'
  | 'TARGET_EXISTS'
  | 'PERMISSION_DENIED'
  | 'INVALID_NAME'
  | 'IO_ERROR'

/** 单条重命名失败。 */
export interface RenameFailure {
  from: string
  to: string
  /** 失败原因码。 */
  code: RenameFailureCode
}

/** 重命名执行报告，桌面端写入 manifest 后返回。 */
export interface RenameReport {
  renamed: number
  failures: RenameFailure[]
  /** manifest 的落盘路径，Web 端为空。 */
  manifestPath?: string
}

/* ------------------------------------------------------------------ *
 * 以下是插件相关的类型骨架。
 *
 * @deprecated 插件接口只保留类型，不注册命令、不接入任何流程（AGENTS §1.5、§8）。
 * Phase 3 会把它们移到 src/engine/plugins.ts 并删掉插件 UI 与运行时，
 * 在那之前先留在这里，避免打断现有编译。
 * ------------------------------------------------------------------ */

/** @deprecated 插件状态。插件不实现，保留类型骨架。 */
export type PluginStatus = 'installed' | 'not-installed' | 'installing' | 'error'

/** @deprecated 插件能力枚举。 */
export type PluginCapability = 'extract-text' | 'extract-semantic' | 'ocr'

/** @deprecated 插件清单。 */
export interface PluginManifest {
  id: string
  name: string
  version: string
  description: string
  supportedExtensions: string[]
  runtimeDependency?: 'pandoc' | 'none'
  installSource: { github?: string; gitcode?: string }
  capabilities: PluginCapability[]
  requiresProgress: boolean
  requiresCancel: boolean
  /** 预留能力的状态：可用或计划中。 */
  status: 'available' | 'planned'
}

/** @deprecated 运行中的插件实例。 */
export interface PluginInstance {
  manifest: PluginManifest
  status: PluginStatus
  binaryPath?: string
}

/** @deprecated 插件调用的返回结构。 */
export interface ExtractResult {
  pluginId: string
  filePath: string
  text?: string
  meta?: Record<string, string | number | boolean>
}

/** @deprecated 插件调用的可选参数。 */
export interface PluginRunOptions {
  signal?: AbortSignal
  onProgress?: (ratio: number, message?: string) => void
}
