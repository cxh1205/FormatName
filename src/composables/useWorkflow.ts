/**
 * 六步状态机的唯一入口。
 *
 * 规则（推进、重置）**全部走引擎**：桌面端由 Rust 计算，网页端由 TypeScript 计算，
 * 两端读同一份 `spec/conformance` 夹具，行为一致（AGENTS.md §1.11）。
 *
 * 异步规则与「pending 守卫」：
 * - 规则计算在途时，「下一步」与步骤直达按钮**禁用**（宁可晚一帧，不可放行错误状态）；
 * - 过期结果用序列号丢弃（`token` 比对）。
 */

import { computed, reactive, ref, watch } from 'vue'
import { useDebounceFn } from '@vueuse/core'

import { engine } from '../engine'
import type { FileSourceState, FormatSegment, MappingPair, RosterData, StepIndex, WorkflowState } from '../engine/contract'
import { STEPS } from '../engine/contract'

/** 防抖保存间隔：切步骤和改数据都很频繁，300ms 足够合并掉连续写入。 */
const SAVE_DEBOUNCE_MS = 300

/** 模块级单例：状态用 composables 的模块级 reactive 共享，不引入 Pinia。 */
const state = reactive<WorkflowState>({
  step: 1,
  rosterFingerprint: '',
  roster: null,
  selectedKeywords: [],
  formatSegments: [],
  fileSource: { mode: 'pasted-list', entries: [] },
  mappings: [],
  version: 2,
  revision: 0,
  updatedAt: '',
})

/** 最近一次切换的方向，StepTransition 用它决定滑动方向。 */
const direction = ref<'forward' | 'backward'>('forward')

/** 是否已经完成一次恢复。恢复前不写盘，避免把默认空状态覆盖掉磁盘上的进度。 */
const hydrated = ref(false)

/** 正在写盘。 */
const saving = ref(false)

/** 上次保存完成的时间戳，用于底部状态提示。 */
const lastSavedAt = ref<number | null>(null)

/** 规则计算是否在途。UI 用它禁用「下一步」与步骤直达。 */
const evaluating = ref(false)

/** 规则评估结果。 */
const evaluation = ref<{
  blockReason: 'NO_ROSTER' | 'NO_KEYWORD' | 'NO_FORMAT_FIELD' | 'NO_FILES' | 'UNMAPPED_FILES' | null
  canAdvance: boolean
  furthestReachable: StepIndex
  clampedStep: StepIndex
} | null>(null)

/** 评估序列号：只有最新一次的结果会被采纳。 */
let evaluationToken = 0

/** 立即写盘。防抖到期和页面卸载时都会走这里。 */
async function saveNow(): Promise<void> {
  if (!hydrated.value) return
  saving.value = true
  try {
    await engine.saveState(snapshotWorkflowState(state))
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

/** 去掉 Vue 的响应式代理，得到可直接序列化的普通对象。 */
function snapshotWorkflowState(current: WorkflowState): WorkflowState {
  return JSON.parse(JSON.stringify(current)) as WorkflowState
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
 * 重新评估当前状态的规则。
 *
 * 用序列号丢弃过期结果：状态连续变化时，只有最后一次评估会被采纳。
 */
async function refreshEvaluation(): Promise<void> {
  const token = ++evaluationToken
  evaluating.value = true
  try {
    const result = await engine.evaluate(snapshotWorkflowState(state))
    if (token !== evaluationToken) return
    evaluation.value = result
  } catch (error) {
    if (token !== evaluationToken) return
    console.error('评估工作流状态失败', error)
    evaluation.value = null
  } finally {
    if (token === evaluationToken) evaluating.value = false
  }
}

/**
 * 重新载入磁盘上的状态（桌面端窗口聚焦或收到 state_changed 事件时调用）。
 *
 * 只在桌面端有意义：网页端的「磁盘」就是 localStorage，没有跨进程并发问题。
 */
async function reloadFromDisk(): Promise<void> {
  if (!engine.capabilities.sharedState) return
  try {
    const loaded = await engine.loadState()
    const clean = loaded ? await engine.sanitizeState(loaded) : null
    if (!clean) return
    // 别的进程改了状态：只更新内容，不动当前步骤（避免把用户拽走）。
    Object.assign(state, clean)
    await refreshEvaluation()
  } catch (error) {
    console.error('重新载入工作流状态失败', error)
  }
}

/**
 * 启动时恢复上次的状态。Web 端从 localStorage、桌面端从状态文件，
 * 拿到脏数据时净化失败就按空工作流启动。
 */
export async function initializeWorkflow(): Promise<void> {
  if (hydrated.value) return
  try {
    const loaded = await engine.loadState()
    const clean = loaded ? await engine.sanitizeState(loaded) : null
    if (clean) Object.assign(state, clean)
  } catch (error) {
    console.error('恢复工作流状态失败，按新会话启动', error)
  }
  hydrated.value = true
  await refreshEvaluation()
  // 花名册可能已被删掉或从未成功保存：把步骤钳制到数据支持的范围内。
  state.step = evaluation.value?.clampedStep ?? state.step
  // 恢复完成后再开始监听：后续任何关键状态变更都会触发防抖保存。
  watch(state, () => void persist(), { deep: true })

  if (typeof window !== 'undefined') {
    // 带锚点的深链接：数据允许时直接落到该步骤
    const deepLinked = stepFromHash(window.location.hash)
    if (deepLinked !== null && deepLinked <= (evaluation.value?.furthestReachable ?? 1)) {
      direction.value = deepLinked < state.step ? 'backward' : 'forward'
      state.step = deepLinked
    }
    window.history.replaceState(null, '', stepHash(state.step))

    // 步骤变化时让 URL 锚点跟随（SPA 路由）。
    // 这里用 replaceState 而不是 pushState：安卓返回键要能一下退出页面，
    // 每换一步就压一条历史的话，用户得按六次才能离开（见 useBackOverlay 的说明）。
    watch(
      () => state.step,
      (value) => {
        if (suppressHashSync) return
        const next = stepHash(value)
        if (window.location.hash !== next) window.history.replaceState(null, '', next)
      },
      { flush: 'sync' },
    )

    window.addEventListener('popstate', () => {
      const target = stepFromHash(window.location.hash)
      const reachable = evaluation.value?.furthestReachable ?? 1
      if (target === null || target > reachable) {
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

  // 桌面端：窗口重新聚焦或收到 state_changed 事件时重新载入状态，
  // 避免把 fmn 的改动覆盖掉。网页端是空实现（状态就在 localStorage 里）。
  await engine.onStateChanged(reloadFromDisk)
}

/** 清空持久化状态并回到第 1 步。 */
export async function resetWorkflow(): Promise<void> {
  try {
    await engine.clearState()
  } catch (error) {
    console.error('清空工作流状态失败', error)
  }
  Object.assign(state, {
    step: 1,
    rosterFingerprint: '',
    roster: null,
    selectedKeywords: [],
    formatSegments: [],
    fileSource: { mode: 'pasted-list', entries: [] },
    mappings: [],
    version: 2,
    revision: 0,
    updatedAt: '',
  })
  lastSavedAt.value = null
  direction.value = 'backward'
  await refreshEvaluation()
}

/**
 * 六步状态机的唯一入口。
 * 组件只通过这里读状态、改步骤。
 */
export function useWorkflow() {
  const step = computed<StepIndex>(() => state.step)

  /** 当前步骤不能前进的原因，null 表示可以前进。 */
  const blockReason = computed(() => evaluation.value?.blockReason ?? null)

  /** 能否前进：规则在途时一律 false（pending 守卫）。 */
  const canGoNext = computed(() => !evaluating.value && evaluation.value?.canAdvance === true)

  const canGoPrev = computed(() => state.step > 1)

  /** 数据支持的最远步骤：顶部导航允许直接点过去。 */
  const furthestReachable = computed(() => evaluation.value?.furthestReachable ?? 1)

  /** 跳到任意步骤：向前必须逐级通过校验，回退不受限。 */
  async function goTo(target: StepIndex): Promise<void> {
    if (target === state.step) return
    if (target < state.step) {
      direction.value = 'backward'
      state.step = target
      return
    }
    await refreshEvaluation()
    let cursor = state.step
    while (cursor < target) {
      if (!evaluation.value?.canAdvance) return
      cursor = (cursor + 1) as StepIndex
    }
    direction.value = 'forward'
    state.step = target
  }

  async function next(): Promise<void> {
    if (state.step >= 6) return
    await goTo((state.step + 1) as StepIndex)
  }

  async function prev(): Promise<void> {
    if (state.step === 1) return
    await goTo((state.step - 1) as StepIndex)
  }

  /**
   * 采用一份花名册。
   * 指纹变化时按 5.3 第 2 条清空第 2–6 步的派生状态并把步骤落到第 2 步；
   * 指纹相同（重复上传同一份）则只覆盖数据，不动当前进度。
   */
  async function applyRoster(roster: RosterData): Promise<void> {
    const reset = await engine.resetAfterRosterChange(snapshotWorkflowState(state), roster)
    if (reset) {
      Object.assign(state, reset)
      direction.value = 'forward'
      await refreshEvaluation()
      return
    }
    state.roster = roster
    state.rosterFingerprint = await engine.rosterFingerprint(roster)
    await refreshEvaluation()
  }

  /**
   * 更新关键词勾选。
   * 清空格式（它引用的列可能已被取消），但**保留第 5 步的映射**——按 5.3 第 6 条，
   * 映射只在花名册被替换或文件来源被更换时清空。程序补默认值时传 keepStep。
   */
  async function setKeywords(
    keywords: string[],
    options: { keepStep?: boolean } = {},
  ): Promise<void> {
    const sameOrder =
      keywords.length === state.selectedKeywords.length &&
      keywords.every((keyword, index) => keyword === state.selectedKeywords[index])
    if (sameOrder) return

    if (options.keepStep) {
      state.selectedKeywords = [...keywords]
      state.formatSegments = []
      await refreshEvaluation()
      return
    }

    const next = await engine.resetAfterKeywordChange(snapshotWorkflowState(state), keywords)
    Object.assign(state, next)
    direction.value = 'forward'
    await refreshEvaluation()
  }

  /**
   * 更新命名格式。
   * 第 4 步的文件列表与第 5 步的映射都保留；新文件名按新格式重算。
   * 程序补默认格式时传 keepStep，避免进入第 3 步就被推到第 4 步。
   */
  async function setFormatSegments(
    segments: FormatSegment[],
    options: { keepStep?: boolean } = {},
  ): Promise<void> {
    const same = JSON.stringify(segments) === JSON.stringify(state.formatSegments)
    if (same) return

    if (options.keepStep) {
      state.formatSegments = segments.map((segment) => ({ ...segment }))
      await refreshEvaluation()
      return
    }

    const next = await engine.resetAfterFormatChange(snapshotWorkflowState(state), segments)
    Object.assign(state, next)
    direction.value = 'forward'
    await refreshEvaluation()
  }

  /**
   * 更新第 4 步的文件来源。
   * 文件清单变了，旧的文件名 → 学生对应关系必然失效，因此清空第 5–6 步的映射。
   */
  async function setFileSource(fileSource: FileSourceState): Promise<void> {
    if (isSameFileSource(fileSource, state.fileSource)) return
    const next = await engine.resetAfterFileSourceChange(
      snapshotWorkflowState(state),
      fileSource,
    )
    Object.assign(state, next)
    direction.value = 'forward'
    await refreshEvaluation()
  }

  /** 写入映射。映射是第 5 步的用户决策，不触发任何步骤回退。 */
  async function setMappings(mappings: MappingPair[]): Promise<void> {
    state.mappings = mappings.map((mapping) => ({ ...mapping }))
    await refreshEvaluation()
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
    evaluating,
    evaluation,
    lastSavedAt,
    goTo,
    next,
    prev,
    applyRoster,
    setKeywords,
    setFormatSegments,
    setFileSource,
    setMappings,
    refreshEvaluation,
    reloadFromDisk,
  }
}
