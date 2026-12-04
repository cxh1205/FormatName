/**
 * fmn CLI 的本地类型与通用结构。
 *
 * 领域类型（WorkflowState 等）一律复用 src/lib/types.ts，这里只放 CLI 自身需要的：
 * 配置容器、命令返回结构、运行时选项。
 */

import type { ShellKind } from '../../src/lib/shell'
import type { WorkflowState } from '../../src/lib/types'

/** fmn 配置文件顶层结构。state 直接复用 GUI 的 WorkflowState，字段变更两边同步。 */
export interface FmnConfig {
  /** fmn 配置结构版本。 */
  version: number
  /** 六步工作流状态，与 GUI 同一契约。 */
  state: WorkflowState
  /** 生成命令时偏好的 shell。 */
  shell?: ShellKind
  /** 上次使用过的作业文件夹。 */
  folder?: string
}

/** 命令的统一返回结构。--json 时序列化成 { ok, data?, error? }。 */
export interface CliResult<T = unknown> {
  ok: boolean
  data?: T
  error?: string
}

/** 一次运行携带的全局选项。 */
export interface RunOptions {
  /** 以 JSON 输出，供脚本与 AI 消费。 */
  json: boolean
  /** 显式指定的配置文件路径。 */
  configPath?: string
  /** 显式指定的作业目录。 */
  folder?: string
}

/** 参数解析结果。 */
export interface ParsedArgs {
  /** 第一个位置参数，如 status / roster / keywords。 */
  command: string
  /** 其余位置参数。 */
  positionals: string[]
  /** 以 key → value 收集的选项；无值选项 value 为 true。 */
  flags: Map<string, string | boolean | string[]>
  /** 是否请求了帮助。 */
  help: boolean
}
