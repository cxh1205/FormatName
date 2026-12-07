/**
 * 网页端引擎的纯逻辑入口。
 *
 * 这里是 packages/core-ts 的公共 API 面：领域类型、统计、推荐、匹配、命名、
 * 计划、shell 命令、工作流规则与状态净化。
 *
 * 约束（AGENTS.md §1）：
 * - 零 DOM、零平台 API、零网络；
 * - 零 UI 文案：只返回码，文案由外壳按 spec/messages/*.json 映射。
 */

export * from './types'
export * from './roster'
export * from './keywords'
export * from './keywordPolicy'
export * from './matching'
export * from './naming'
export * from './renamePlan'
export * from './fileList'
export * from './naturalSort'
export * from './filename'
export * from './shell'
export * from './workflowRules'
export * from './persistence'
export * from './xlsx'
