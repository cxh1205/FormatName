import { computed, reactive, ref, watch } from 'vue'
import { useDebounceFn } from '@vueuse/core'
import {
  clearWorkflowState,
  createEmptyWorkflow,
  loadWorkflowState,
  saveWorkflowState,
} from '../lib/backend'
import { sanitizeWorkflowState, snapshotWorkflowState } from '../lib/persistence'
import {
  STEPS,
  type FileSourceState,
  type FormatSegment,
  type MappingPair,
  type RosterData,
  type StepIndex,
  type WorkflowState,
} from '../lib/types'
import {
  advanceBlockReason,
  canAdvance,
  nextStepOf,
  resetAfterFileSourceChange,
  resetAfterFormatChange,
  resetAfterKeywordChange,
  resetAfterRosterChange,
  rosterFingerprint,
} from '../lib/workflowRules'

/** 防抖保存间隔：切步骤和改数据都很频繁，300ms 足够合并掉连续写入。 */
const SAVE_DEBOUNCE_MS = 300

/** 模块级单例：状态用 composables 的模块级 reactive 共享，不引入 Pinia。 */
const state = reactive<WorkflowState>(createEmptyWorkflow())

/** 最近一次切换的方向，StepTransition 用它决定滑动方向。 */
const direction = ref<'forward' | 'backward'>('forward')

/** 是否已经完成一次恢复。恢复前不写盘，避免把默认空状态覆盖掉磁盘上的进度。 */
const hydrated = ref(false)

/** 正在写盘。 */
const saving = ref(false)

/** 上次保存完成的时间戳，用于底部状态提示。 */
const lastSavedAt = ref<number | null>(null)

const persist = useDebounceFn(async () => {
  saving.value = true
  try {
    await saveWorkflowState(snapshotWorkflowState(state))
    lastSavedAt.value = Date.now()
  } catch (error) {
    console.error('保存工作流状态失败', error)
  } finally {
    saving.value = false
  }
}, SAVE_DEBOUNCE_MS)

/**
 * 启动时恢复上次的状态。Web 端从 localStorage、桌面端从状态文件，
 * 拿到脏数据时净化失败就按空工作流启动。
 */
export async function initializeWorkflow(): Promise<void> {
  if (hydrated.value) return
  try {
    const loaded = await loadWorkflowState()
    const clean = sanitizeWorkflowState(loaded)
    if (clean) Object.assign(state, clean)
  } catch (error) {
    console.error('恢复工作流状态失败，按新会话启动', error)
  }
  hydrated.value = true
  // 恢复完成后再开始监听：后续任何关键状态变更都会触发防抖保存。
  watch(state, () => void persist(), { deep: true })
}

/** 清空持久化状态并回到第 1 步。 */
export async function resetWorkflow(): Promise<void> {
  try {
    await clearWorkflowState()
  } catch (error) {
    console.error('清空工作流状态失败', error)
  }
  Object.assign(state, createEmptyWorkflow())
  lastSavedAt.value = null
  direction.value = 'backward'
}

/**
 * 六步状态机的唯一入口。
 * 组件只通过这里读状态、改步骤；派生数据的写入在后续提交里补到同一批 action 上。
 */
export function useWorkflow() {
  const step = computed<StepIndex>(() => state.step)

  /** 当前步骤不能前进的原因，null 表示可以前进。 */
  const blockReason = computed(() => advanceBlockReason(state, state.step))

  const canGoNext = computed(() => canAdvance(state, state.step))
  const canGoPrev = computed(() => state.step > 1)

  /** 跳到任意步骤：向前必须逐级通过校验，回退不受限。 */
  function goTo(target: StepIndex): void {
    if (target === state.step) return
    if (target < state.step) {
      direction.value = 'backward'
      state.step = target
      return
    }
    let cursor = state.step
    while (cursor < target) {
      if (!canAdvance(state, cursor)) return
      cursor = nextStepOf(cursor) as StepIndex
    }
    direction.value = 'forward'
    state.step = target
  }

  function next(): void {
    const target = nextStepOf(state.step)
    if (target === null) return
    goTo(target)
  }

  function prev(): void {
    if (state.step === 1) return
    goTo((state.step - 1) as StepIndex)
  }

  /**
   * 采用一份花名册。
   * 指纹变化时按第 5.3 节的规则清空第 2–6 步的派生状态并重置到第 2 步；
   * 指纹相同（重复上传同一份）则只覆盖数据，不动当前进度。
   */
  function applyRoster(roster: RosterData): void {
    const reset = resetAfterRosterChange(state, roster)
    if (reset) {
      Object.assign(state, reset)
      direction.value = 'forward'
      return
    }
    state.roster = roster
    state.rosterFingerprint = rosterFingerprint(roster)
  }

  /**
   * 更新关键字勾选。
   * 用户在第 2 步改动时按规则清空第 3–6 步并把步骤重置为 3；
   * 程序补默认值时传 keepStep，避免刚进入第 2 步就被推走。
   */
  function setKeywords(keywords: string[], options: { keepStep?: boolean } = {}): void {
    const sameOrder =
      keywords.length === state.selectedKeywords.length &&
      keywords.every((keyword, index) => keyword === state.selectedKeywords[index])
    if (sameOrder) return

    if (options.keepStep) {
      state.selectedKeywords = [...keywords]
      state.formatSegments = []
      state.mappings = []
      return
    }

    Object.assign(state, resetAfterKeywordChange(state, keywords))
    direction.value = 'forward'
  }

  /**
   * 更新命名格式。
   * 用户在第 3 步改动时清空第 5–6 步的映射（第 4 步文件列表保留）；
   * 程序补默认格式时传 keepStep，避免进入第 3 步就被推到第 4 步。
   */
  function setFormatSegments(segments: FormatSegment[], options: { keepStep?: boolean } = {}): void {
    const same = JSON.stringify(segments) === JSON.stringify(state.formatSegments)
    if (same) return

    if (options.keepStep) {
      state.formatSegments = segments.map((segment) => ({ ...segment }))
      state.mappings = []
      return
    }

    Object.assign(state, resetAfterFormatChange(state, segments))
    direction.value = 'forward'
  }

  /**
   * 更新第 4 步的文件来源。
   * 更换来源（含重新列目录）会清空第 5–6 步的映射；花名册与格式保持不变。
   */
  function setFileSource(fileSource: FileSourceState, options: { keepStep?: boolean } = {}): void {
    const same = JSON.stringify(fileSource) === JSON.stringify(state.fileSource)
    if (same) return

    if (options.keepStep) {
      state.fileSource = { ...fileSource, entries: [...fileSource.entries] }
      state.mappings = []
      return
    }

    Object.assign(state, resetAfterFileSourceChange(state, fileSource))
    direction.value = 'forward'
  }

  /** 写入映射。映射是第 5 步的用户决策，不触发任何步骤回退。 */
  function setMappings(mappings: MappingPair[]): void {
    state.mappings = mappings.map((mapping) => ({ ...mapping }))
  }

  return {
    state,
    steps: STEPS,
    step,
    direction,
    blockReason,
    canGoNext,
    canGoPrev,
    hydrated,
    saving,
    lastSavedAt,
    goTo,
    next,
    prev,
    applyRoster,
    setKeywords,
    setFormatSegments,
    setFileSource,
    setMappings,
  }
}
