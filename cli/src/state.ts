/**
 * CLI 的工作流状态工厂与推进规则适配。
 *
 * GUI 的 createEmptyWorkflow 在 backend.ts（会引入 Tauri），CLI 不能碰。
 * 这里按同样的契约造一份空状态，推进 / 重置规则直接复用 workflowRules。
 */

import { STATE_SCHEMA_VERSION, type WorkflowState } from '../../src/lib/types'
import { clampStepToData } from '../../src/lib/workflowRules'

export function createEmptyState(): WorkflowState {
  return {
    step: 1,
    rosterFingerprint: '',
    roster: null,
    selectedKeywords: [],
    formatSegments: [],
    fileSource: { mode: 'pasted-list', entries: [] },
    mappings: [],
    version: STATE_SCHEMA_VERSION,
    revision: 0,
    updatedAt: '',
  }
}

/** 用数据约束钳制 step，避免手改 / 旧配置把状态停在没有数据支撑的步骤上。 */
export function effectiveStep(state: WorkflowState): WorkflowState['step'] {
  return clampStepToData(state)
}
