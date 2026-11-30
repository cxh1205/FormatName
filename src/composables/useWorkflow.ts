import { computed, reactive, ref } from 'vue'
import { createEmptyWorkflow } from '../lib/backend'
import { STEPS, type StepIndex, type WorkflowState } from '../lib/types'
import { advanceBlockReason, canAdvance, nextStepOf } from '../lib/workflowRules'

/** 模块级单例：状态用 composables 的模块级 reactive 共享，不引入 Pinia。 */
const state = reactive<WorkflowState>(createEmptyWorkflow())

/** 最近一次切换的方向，StepTransition 用它决定滑动方向。 */
const direction = ref<'forward' | 'backward'>('forward')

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

  return {
    state,
    steps: STEPS,
    step,
    direction,
    blockReason,
    canGoNext,
    canGoPrev,
    goTo,
    next,
    prev,
  }
}
