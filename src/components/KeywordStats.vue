<script setup lang="ts">
import { formatRate } from '../lib/ui/text'
import type { RosterColumnStats } from '../engine/contract'
import { headerLabel, t } from '../i18n'

const props = defineProps<{
  stats: RosterColumnStats[]
  selected: string[]
}>()

const emit = defineEmits<{ toggle: [header: string] }>()

function isSelected(header: string): boolean {
  return props.selected.includes(header)
}

function priorityOf(header: string): number {
  return props.selected.indexOf(header) + 1
}
</script>

<template>
  <div class="stats">
    <button
      v-for="item in stats"
      :key="item.index"
      type="button"
      class="stat-card"
      :class="{ selected: isSelected(item.header) }"
      :aria-pressed="isSelected(item.header)"
      @click="emit('toggle', item.header)"
    >
      <span class="stat-main">
        <span class="checkbox" aria-hidden="true">{{ isSelected(item.header) ? '✓' : '' }}</span>
        <span class="stat-title">
          <strong>{{ headerLabel(item.header) }}</strong>
          <span class="faint tiny">{{ t('第 {index} 列', { index: item.index + 1 }) }}</span>
        </span>
        <span v-if="isSelected(item.header)" class="chip chip-accent">
          {{ t('优先级 {priority}', { priority: priorityOf(item.header) }) }}
        </span>
      </span>

      <span class="stat-metrics">
        <span class="metric">
          <span class="metric-value">{{ formatRate(item.nonEmptyRate) }}</span>
          <span class="metric-label">{{ t('非空率') }}</span>
        </span>
        <span class="metric">
          <span class="metric-value">{{ item.unique }}</span>
          <span class="metric-label">{{ t('唯一值') }}</span>
        </span>
        <span class="metric">
          <span class="metric-value" :class="{ warn: item.duplicateGroups > 0 }">{{ item.duplicateGroups }}</span>
          <span class="metric-label">{{ t('重复组') }}</span>
        </span>
      </span>

      <span class="rate-track" aria-hidden="true">
        <span class="rate-fill" :style="{ width: `${Math.round(item.nonEmptyRate * 100)}%` }" />
      </span>
    </button>
  </div>
</template>

<style scoped>
.stats {
  display: grid;
  gap: var(--space-2);
}

.stat-card {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
  padding: var(--space-3) var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface);
  text-align: left;
  cursor: pointer;
  transition: border-color 140ms ease, background-color 140ms ease, box-shadow 140ms ease;
}

.stat-card:hover {
  border-color: var(--border-strong);
  background: var(--surface-hover);
}

.stat-card.selected {
  border-color: color-mix(in srgb, var(--accent) 55%, transparent);
  background: var(--accent-softer);
  box-shadow: inset 0 0 0 1px color-mix(in srgb, var(--accent) 28%, transparent);
}

.stat-main {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  min-width: 0;
}

.checkbox {
  display: grid;
  place-items: center;
  width: 18px;
  height: 18px;
  flex: none;
  border-radius: 5px;
  border: 1.5px solid var(--border-strong);
  background: var(--surface);
  color: var(--accent-contrast);
  font-size: 11px;
  line-height: 1;
}

.stat-card.selected .checkbox {
  border-color: var(--accent);
  background: var(--accent);
}

.stat-title {
  display: flex;
  align-items: baseline;
  gap: 7px;
  min-width: 0;
}

.stat-title strong {
  font-size: 14px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.tiny {
  font-size: 11.5px;
}

.stat-main .chip {
  margin-left: auto;
  flex: none;
}

.stat-metrics {
  display: flex;
  gap: var(--space-4);
  padding-left: 26px;
}

.metric {
  display: flex;
  align-items: baseline;
  gap: 5px;
}

.metric-value {
  font-size: 14px;
  font-weight: 660;
  font-variant-numeric: tabular-nums;
}

.metric-value.warn {
  color: var(--warning);
}

.metric-label {
  font-size: 11.5px;
  color: var(--text-faint);
}

.rate-track {
  display: block;
  height: 3px;
  margin-left: 26px;
  border-radius: 999px;
  background: var(--surface-muted);
  overflow: hidden;
}

.rate-fill {
  display: block;
  height: 100%;
  border-radius: inherit;
  background: color-mix(in srgb, var(--accent) 60%, transparent);
  transition: width 220ms var(--step-easing);
}
</style>
