/* ==================== 基础类型定义 ==================== */

/** 操作系统命令类型 */
export type OSType = 'windows-ps' | 'windows-cmd' | 'macos' | 'linux'

/** 文件名条目 */
export interface FileEntry {
  /** 原始完整文件名（含后缀） */
  originalName: string
  /** 文件名（不含后缀） */
  name: string
  /** 后缀名（含点，如 ".txt"；无后缀则为空字符串） */
  extension: string
  /** 新文件名（重命名后，不含后缀） */
  newName: string | null
  /** 该文件的处理状态 */
  status: FileStatus
  /** 手动修正时的候选文件名列表 */
  candidateNames?: string[]
}

/** 文件处理状态 */
export type FileStatus = 'ready' | 'manual' | 'skipped' | 'conflict'

/** 表格列信息 */
export interface TableColumn {
  /** 列唯一标识 */
  id: string
  /** 表头名称（可编辑） */
  name: string
  /** 该列所有行的值 */
  values: string[]
  /** 是否被选为关键词 */
  selected: boolean
  /** 推荐状态 */
  recommendation: RecommendationStatus
  /** 推荐/不推荐的原因 */
  reason: string | null
}

/** 推荐状态 */
export type RecommendationStatus = 'recommended' | 'not-recommended' | 'neutral'

/** 表格数据 */
export interface TableData {
  /** 列定义 */
  columns: TableColumn[]
  /** 行数据（二维数组，按列索引对应） */
  rows: string[][]
  /** 行数 */
  rowCount: number
  /** 来源文件名 */
  sourceFileName?: string
}

/** 命名构建块 */
export interface NamingSegment {
  /** 唯一标识 */
  id: string
  /** 类型 */
  type: 'keyword' | 'connector' | 'custom'
  /** 显示文本 */
  label: string
  /** 实际值（用于拼接） */
  value: string
}

/** 步骤状态 */
export type StepStatus = 'locked' | 'available' | 'current' | 'completed'

/** 步骤信息 */
export interface StepInfo {
  /** 步骤编号 */
  id: number
  /** 步骤名称 */
  name: string
  /** 路由路径 */
  path: string
  /** 所属路径 */
  routePath: 'A' | 'B'
  /** 状态 */
  status: StepStatus
  /** 前置步骤编号 */
  prerequisites: number[]
}

/** 导入表格的 Tab 类型 */
export type ImportTabType = 'file' | 'paste' | 'markdown'

/** 应用程序持久化状态 */
export interface AppPersistedState {
  /** 数据版本号 */
  version: number
  /** 步骤1：文件名列表 */
  fileEntries: FileEntry[]
  /** 用户操作系统选择 */
  osType: OSType
  /** 步骤2：表格数据 */
  tableData: TableData | null
  /** 步骤3：关键词选择 */
  selectedKeywordIds: string[]
  /** 步骤4：命名规则 */
  namingSegments: NamingSegment[]
  /** 步骤4：自定义连接符列表 */
  customConnectors: string[]
  /** 当前步骤 */
  currentStep: number
  /** 用户已完成的最高步骤 */
  maxCompletedStep: number
}
