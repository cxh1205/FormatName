<script setup lang="ts">
import { VueDraggable } from 'vue-draggable-plus'
import type { FormatSegment } from '../engine/contract'
import { t } from '../i18n'

const props = withDefaults(
  defineProps<{
    segments: FormatSegment[]
    /** 与调色板共用的 Sortable 组名，默认 format。 */
    group?: string
    /** 字段名 → 非法字符提示，命中时整块标红并显示原因。 */
    issues?: Record<string, string>
    /** 调色板拖拽悬停在编排区上方时为 true。 */
    dropActive?: boolean
  }>(),
  { group: 'format', issues: () => ({}), dropActive: false },
)

function issueOf(segment: FormatSegment): string {
  if (segment.kind !== 'field') return ''
  return props.issues[segment.value] ?? ''
}

const emit = defineEmits<{
  'update:segments': [segments: FormatSegment[]]
  remove: [id: string]
}>()

function onUpdate(value: FormatSegment[] | undefined): void {
  emit('update:segments', value ?? [])
}
</script>

<template>
  <div class="segment-wrap">
    <!-- animation: 180 是避让动画的关键，不要改成更重的动画库 -->
    <!-- Windows 的 WebView2 里原生 HTML5 拖拽不可靠，必须走 Sortable 的 fallback 模式 -->
    <!-- 整块字段都可拖动，只有删除按钮被 filter 排除 -->
    <VueDraggable
      :model-value="props.segments"
      :animation="180"
      :group="props.group"
      filter=".segment-remove"
      ghost-class="segment-ghost"
      drag-class="segment-dragging"
      :force-fallback="true"
      :fallback-on-body="true"
      :fallback-tolerance="4"
      :swap-threshold="0.65"
      class="segment-list"
      :class="{ empty: props.segments.length === 0, 'drop-active': props.dropActive }"
      @update:model-value="onUpdate"
    >
      <div
        v-for="segment in props.segments"
        :key="segment.id"
        class="segment"
        :class="[segment.kind, { invalid: issueOf(segment) !== '' }]"
        :title="issueOf(segment)"
      >
        <span class="drag-handle" aria-hidden="true" :title="t('拖动整块调整顺序')">⣿</span>
        <span v-if="segment.kind === 'field'" class="segment-field">{{ segment.value }}</span>
        <span v-else class="segment-separator">“{{ segment.value }}”</span>
        <button
          type="button"
          class="segment-remove"
          :aria-label="t('移除 {name}', { name: segment.value })"
          :title="t('移除')"
          @click="emit('remove', segment.id)"
        >
          ✕
        </button>
      </div>
    </VueDraggable>
    <!-- 空状态提示放在拖拽容器外面：容器里的子元素会被 Sortable 当成可拖项 -->
    <p v-if="props.segments.length === 0" class="empty-hint">
      {{ t('把下方的字段与分隔符拖进来，或直接点击添加') }}
    </p>
  </div>
</template>

<style scoped>
.segment-wrap {
  position: relative;
}

.segment-list {
  display: flex;
  flex-wrap: wrap;
  align-items: flex-start;
  gap: var(--space-2);
  min-height: 78px;
  padding: var(--space-3);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  background: var(--surface-muted);
}

.empty-hint {
  position: absolute;
  inset: 0;
  display: flex;
  align-items: center;
  justify-content: center;
  margin: 0;
  color: var(--text-faint);
  font-size: 12.5px;
  pointer-events: none;
}

/* 调色板拖到上方时给出落点提示 */
.segment-list.drop-active {
  border-color: var(--accent);
  background: var(--accent-softer);
}

.segment {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  /* 宽度跟内容走：短字段就是小胶囊，只有内容超出可用宽度时才换行 */
  width: fit-content;
  max-width: 100%;
  padding: 6px 8px 6px 6px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--surface);
  box-shadow: var(--shadow-sm);
  cursor: grab;
  user-select: none;
  transition: box-shadow 140ms ease, border-color 140ms ease;
}

.segment:active {
  cursor: grabbing;
}

.segment:hover {
  border-color: var(--border-strong);
}

.segment.field {
  border-color: color-mix(in srgb, var(--accent) 32%, transparent);
}

/* 该列出现过非法文件名字符：整块标红，悬停看原因 */
.segment.invalid {
  border-color: var(--danger);
  background: var(--danger-soft);
}

.segment.invalid .segment-field {
  color: var(--danger);
  text-decoration: underline wavy color-mix(in srgb, var(--danger) 60%, transparent);
}

.drag-handle {
  cursor: grab;
  color: var(--text-faint);
  font-size: 12px;
  line-height: 1;
}

.drag-handle:active {
  cursor: grabbing;
}

.segment-field {
  min-width: 0;
  white-space: normal;
  overflow-wrap: anywhere;
  line-height: 1.4;
  font-size: 13px;
  font-weight: 600;
  color: var(--accent);
}

.segment-separator {
  font-family: var(--font-mono);
  font-size: 13px;
  color: var(--text-muted);
  white-space: pre;
  min-width: 8px;
  text-align: center;
}

/* 拖拽手柄与删除按钮固定宽度，避免被长字段挤压 */
.drag-handle,
.segment-remove {
  flex: none;
}

.segment-remove {
  display: grid;
  place-items: center;
  width: 18px;
  height: 18px;
  border: 0;
  border-radius: 5px;
  background: transparent;
  color: var(--text-faint);
  font-size: 10px;
  cursor: pointer;
  transition: background-color 120ms ease, color 120ms ease;
}

.segment-remove:hover {
  background: var(--danger-soft);
  color: var(--danger);
}

.segment-ghost {
  opacity: 0.4;
  background: var(--accent-soft);
  border-style: dashed;
}

/* fallback 模式下被拖动的元素，保持在可视区内且不遮挡边缘 */
.segment-dragging {
  opacity: 0.95;
  z-index: 50;
  box-shadow: var(--shadow-pop);
}
</style>
