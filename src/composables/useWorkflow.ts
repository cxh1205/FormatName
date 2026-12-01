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
  clampStepToData,
  furthestReachableStep,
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

/** 立即写盘。防抖到期和页面卸载时都会走这里。 */
async function saveNow(): Promise<void> {
  if (!hydrated.value) return
  saving.value = true
  try {
    await saveWorkflowState(snapshotWorkflowState(state))
    lastSavedAt.value = Date.now()
  } catch (error) {
    console.error('保存工作流状态失败', error)
  } finally {
    saving.value = false
  }
}

const persist = useDebounceFn(saveNow, SAVE_DEBOUNCE_MS)

/** 页面隐藏或关闭时把待写状态立刻落盘，避免 300ms 窗口里丢进度。 */
function flushPendingSave(): void {
  void saveNow()
}

/** 单页面应用的锚点：每一步对应一个可直接收藏/分享的 hash。 */
export function stepHash(step: StepIndex): string {
  return `#/step/${step}`
}

/** 从 hash 解析步骤；非法值返回 null。 */
export function stepFromHash(hash: string): StepIndex | null {
  const matched = /^#\/step\/([1-6])$/.exec(hash)
  return matched ? (Number(matched[1]) as StepIndex) : null
}

/** popstate 时由浏览器改变 hash，此时不应再回写历史，避免死循环。 */
let suppressHashSync = false

/** 同一份文件来源的字段级比较：不依赖对象键序。 */
function isSameFileSource(a: FileSourceState, b: FileSourceState): boolean {
  return (
    a.mode === b.mode &&
    (a.folderPath ?? '') === (b.folderPath ?? '') &&
    (a.pastedText ?? '') === (b.pastedText ?? '') &&
    a.entries.length === b.entries.length &&
    a.entries.every((name, index) => name === b.entries[index])
  )
}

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
  // 花名册可能已被删掉或从未成功保存：把步骤钳制到数据支持的范围内。
  state.step = clampStepToData(state)
  hydrated.value = true
  // 恢复完成后再开始监听：后续任何关键状态变更都会触发防抖保存。
  watch(state, () => void persist(), { deep: true })

  if (typeof window !== 'undefined') {
    // 带锚点的深链接：数据允许时直接落到该步骤
    const deepLinked = stepFromHash(window.location.hash)
    if (deepLinked !== null && deepLinked <= furthestReachableStep(state)) {
      direction.value = deepLinked < state.step ? 'backward' : 'forward'
      state.step = deepLinked
    }
    window.history.replaceState(null, '', stepHash(state.step))

    // 步骤变化时让 URL 锚点跟随（SPA 路由），浏览器前进/后退也能回到对应步骤
    watch(
      () => state.step,
      (value) => {
        if (suppressHashSync) return
        const next = stepHash(value)
        if (window.location.hash !== next) window.history.pushState(null, '', next)
      },
      { flush: 'sync' },
    )

    window.addEventListener('popstate', () => {
      const target = stepFromHash(window.location.hash)
      if (target === null || target > furthestReachableStep(state)) {
        window.history.replaceState(null, '', stepHash(state.step))
        return
      }
      suppressHashSync = true
      direction.value = target < state.step ? 'backward' : 'forward'
      state.step = target
      suppressHashSync = false
    })

    window.addEventListener('pagehide', flushPendingSave)
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'hidden') flushPendingSave()
    })
  }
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

  /** 数据支持的最远步骤：顶部导航允许直接点过去。 */
  const furthestReachable = computed(() => furthestReachableStep(state))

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
   * 指纹变化时按 5.3 第 2 条清空第 2–6 步的派生状态并把步骤落到第 2 步；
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
   * 清空格式（它引用的列可能已被取消），但**保留第 5 步的映射**——按 5.3 第 6 条，
   * 映射只在花名册被替换或文件来源被更换时清空。程序补默认值时传 keepStep。
   */
  function setKeywords(keywords: string[], options: { keepStep?: boolean } = {}): void {
    const sameOrder =
      keywords.length === state.selectedKeywords.length &&
      keywords.every((keyword, index) => keyword === state.selectedKeywords[index])
    if (sameOrder) return

    if (options.keepStep) {
      state.selectedKeywords = [...keywords]
      state.formatSegments = []
      return
    }

    Object.assign(state, resetAfterKeywordChange(state, keywords))
    direction.value = 'forward'
  }

  /**
   * 更新命名格式。
   * 第 4 步的文件列表与第 5 步的映射都保留；新文件名按新格式重算。
   * 程序补默认格式时传 keepStep，避免进入第 3 步就被推到第 4 步。
   */
  function setFormatSegments(segments: FormatSegment[], options: { keepStep?: boolean } = {}): void {
    const same = JSON.stringify(segments) === JSON.stringify(state.formatSegments)
    if (same) return

    if (options.keepStep) {
      state.formatSegments = segments.map((segment) => ({ ...segment }))
      return
    }

    Object.assign(state, resetAfterFormatChange(state, segments))
    direction.value = 'forward'
  }

  /**
   * 更新第 4 步的文件来源。
   * 文件清单变了，旧的文件名 → 学生对应关系必然失效，因此清空第 5–6 步的映射。
   */
  function setFileSource(fileSource: FileSourceState): void {
    if (isSameFileSource(fileSource, state.fileSource)) return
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
    furthestReachable,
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
