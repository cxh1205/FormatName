<script setup lang="ts">
import { computed } from 'vue'
import { STEPS, type StepIndex } from '../lib/types'

const props = defineProps<{
  current: StepIndex
  /** 允许点击到达的最远步骤，默认等于当前步骤。 */
  reachable?: StepIndex
}>()

const emit = defineEmits<{ select: [step: StepIndex] }>()

const maxReachable = computed<StepIndex>(() => props.reachable ?? props.current)

function stateOf(index: StepIndex): 'done' | 'active' | 'todo' {
  if (index === props.current) return 'active'
  // 前序数据没改过时，后面的步骤也能直接点过去，因此和「已完成」同色
  if (index <= maxReachable.value) return 'done'
  return 'todo'
}

function select(index: StepIndex): void {
  if (index > maxReachable.value) return
  emit('select', index)
}
</script>

<template>
  <nav class="indicator" aria-label="工作流步骤">
    <button
      v-for="item in STEPS"
      :key="item.index"
      type="button"
      class="indicator-item"
      :class="stateOf(item.index)"
      :disabled="item.index > maxReachable"
      :aria-current="item.index === current ? 'step' : undefined"
      :title="`${item.index}. ${item.title}：${item.hint}`"
      @click="select(item.index)"
    >
      <span class="indicator-line" aria-hidden="true" />
      <span class="indicator-dot" aria-hidden="true">{{ item.index }}</span>
      <span class="indicator-label">{{ item.title }}</span>
    </button>
  </nav>
</template>

<style scoped>
.indicator {
  display: grid;
  grid-template-columns: repeat(6, 1fr);
  gap: var(--space-1);
  width: 100%;
}

.indicator-item {
  position: relative;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  padding: 6px 2px 8px;
  border: 0;
  background: none;
  color: var(--text-faint);
  cursor: pointer;
  transition: color 160ms ease;
}

.indicator-item:disabled {
  cursor: default;
}

.indicator-item:not(:disabled):hover {
  color: var(--text);
}

/* 圆点之间的连接线：高度由 tokens.css 的变量控制，居中偏移保证调粗后仍对齐 */
.indicator-line {
  position: absolute;
  top: 20px;
  left: calc(-50% + 14px);
  right: calc(50% + 14px);
  height: var(--indicator-line-idle);
  border-radius: 999px;
  background: color-mix(in srgb, var(--border-strong) 85%, transparent);
  transform: translateY(-50%);
  transition: background-color 220ms ease, height 220ms ease;
}

.indicator-item:first-child .indicator-line {
  display: none;
}

.indicator-item.done .indicator-line {
  height: var(--indicator-line-done);
  background: color-mix(in srgb, var(--accent) 75%, transparent);
}

.indicator-item.active .indicator-line {
  height: var(--indicator-line-active);
  background: color-mix(in srgb, var(--accent) 85%, transparent);
}

.indicator-dot {
  position: relative;
  display: grid;
  place-items: center;
  width: 28px;
  height: 28px;
  border-radius: 50%;
  border: 1.5px solid var(--border-strong);
  background: var(--surface);
  color: var(--text-muted);
  font-size: 12px;
  font-weight: 650;
  font-variant-numeric: tabular-nums;
  transition: background-color 200ms ease, border-color 200ms ease, color 200ms ease,
    box-shadow 200ms ease, transform 200ms ease;
}

.indicator-item.done .indicator-dot {
  border-color: color-mix(in srgb, var(--accent) 35%, var(--border-strong));
  background: var(--surface);
  color: var(--text);
  font-weight: 750;
}

.indicator-item.active .indicator-dot {
  border-color: transparent;
  background: var(--accent);
  color: var(--accent-contrast);
  box-shadow: 0 0 0 4px var(--accent-soft);
  transform: scale(1.06);
}

/* 数据还不支持到达的步骤：圆点更浅 */
.indicator-item.todo .indicator-dot {
  opacity: 0.5;
}

/* 非当前步骤的文字统一加粗、灰色；当前步骤用主题色强调 */
.indicator-label {
  font-size: 12px;
  line-height: 1.2;
  white-space: nowrap;
  color: var(--text-muted);
  font-weight: 700;
  letter-spacing: 0.01em;
  transition: color 160ms ease;
}

.indicator-item.active .indicator-label {
  color: var(--accent);
  font-weight: 700;
}

.indicator-item:not(:disabled):hover .indicator-label {
  color: var(--text);
}

@media (max-width: 560px) {
  .indicator-label {
    font-size: 11px;
  }
}
</style>
