<script setup lang="ts">
import { computed, onMounted, ref } from 'vue'
import { VueDraggable } from 'vue-draggable-plus'
import StepPanel from '../StepPanel.vue'
import FormatDraggable from '../FormatDraggable.vue'
import { useFormatBuilder } from '../../composables/useFormatBuilder'
import { useWorkflow } from '../../composables/useWorkflow'
import { newSegmentId } from '../../lib/naming'
import type { FormatSegment } from '../../lib/types'

const {
  fields,
  paletteFields,
  segments,
  separators,
  formatLabel,
  hasField,
  previews,
  duplicateCount,
  ensureDefaults,
  addField,
  addSeparator,
  removeSegment,
  reorder,
  resetToDefault,
} = useFormatBuilder()

const { state } = useWorkflow()
const customSeparator = ref('')

/** 调色板拖拽期间抑制 click，避免「拖一下加两个」。 */
const paletteDragging = ref(false)

function paletteStart(): void {
  paletteDragging.value = true
}

function paletteEnd(): void {
  window.setTimeout(() => {
    paletteDragging.value = false
  }, 0)
}

function addFieldByClick(value: string): void {
  if (paletteDragging.value) return
  addField(value)
}

function addSeparatorByClick(value: string): void {
  if (paletteDragging.value) return
  addSeparator(value)
}

onMounted(ensureDefaults)

interface PaletteItem {
  id: string
  value: string
}

/** 编排区可拖入的字段：花名册的全部表头。 */
const fieldPalette = computed<PaletteItem[]>(() =>
  paletteFields.value.map((header) => ({ id: `field:${header}`, value: header })),
)

const separatorPalette = computed<PaletteItem[]>(() =>
  separators.map((separator) => ({ id: `sep:${separator}`, value: separator })),
)

/** 从调色板拖出时克隆一个新段，不消耗原按钮。 */
const paletteGroup = { name: 'format', pull: 'clone' as const, put: false }

function cloneField(item: PaletteItem): FormatSegment {
  return { id: newSegmentId('field'), kind: 'field', value: item.value }
}

function cloneSeparator(item: PaletteItem): FormatSegment {
  return { id: newSegmentId('sep'), kind: 'separator', value: item.value }
}

function addCustom(): void {
  const value = customSeparator.value
  if (value.trim() === '') return
  addSeparator(value)
  customSeparator.value = ''
}
</script>

<template>
  <StepPanel :index="3" title="格式" hint="拖拽编排命名格式，分隔符是独立元素">
    <template #aside>
      <span class="chip chip-accent">{{ formatLabel || '空格式' }}</span>
    </template>

    <div v-if="paletteFields.length === 0" class="empty">
      <p>花名册还没有表头</p>
      <p class="faint">请回到第 1 步重新解析花名册。</p>
    </div>

    <template v-else>
      <section class="builder">
        <FormatDraggable
          :segments="segments"
          @update:segments="reorder"
          @remove="removeSegment"
        />

        <div class="palette">
          <div class="palette-group">
            <p class="palette-label">字段（拖到上方任意位置，点击则加到末尾）</p>
            <VueDraggable
              :model-value="fieldPalette"
              :group="paletteGroup"
              :sort="false"
              :clone="cloneField"
              :animation="180"
              class="palette-items"
              ghost-class="palette-ghost"
              @start="paletteStart"
              @end="paletteEnd"
            >
              <button
                v-for="item in fieldPalette"
                :key="item.id"
                type="button"
                class="palette-btn field-btn"
                :title="`拖入或点击添加字段「${item.value}」`"
                @click="addFieldByClick(item.value)"
              >
                + {{ item.value }}
              </button>
            </VueDraggable>
          </div>

          <div class="palette-group">
            <p class="palette-label">分隔符（拖到上方任意位置，点击则加到末尾）</p>
            <VueDraggable
              :model-value="separatorPalette"
              :group="paletteGroup"
              :sort="false"
              :clone="cloneSeparator"
              :animation="180"
              class="palette-items"
              ghost-class="palette-ghost"
              @start="paletteStart"
              @end="paletteEnd"
            >
              <button
                v-for="item in separatorPalette"
                :key="item.id"
                type="button"
                class="palette-btn sep-btn"
                :title="`拖入或点击添加分隔符「${item.value}」`"
                @click="addSeparatorByClick(item.value)"
              >
                <span class="sep-preview">{{ item.value === ' ' ? '空格' : item.value }}</span>
              </button>
            </VueDraggable>
            <div class="custom-sep">
              <input
                v-model="customSeparator"
                class="field"
                type="text"
                maxlength="8"
                placeholder="自定义"
                aria-label="自定义分隔符"
                @keydown.enter.prevent="addCustom"
              />
              <button type="button" class="btn btn-sm" :disabled="customSeparator.trim() === ''" @click="addCustom">
                添加
              </button>
            </div>
          </div>
        </div>
      </section>

      <section class="preview">
        <header class="preview-head">
          <h3 class="section-title">实时预览</h3>
          <span class="faint tiny">扩展名保持不变，这里只显示主名</span>
        </header>

        <div v-if="previews.length === 0" class="empty small">
          <p class="faint">花名册没有数据行，无法预览。</p>
        </div>

        <ul v-else class="preview-list">
          <li v-for="row in previews" :key="row.index" class="preview-item">
            <span class="preview-index">{{ row.index + 1 }}</span>
            <span class="preview-name" :class="{ duplicate: row.duplicate }">
              {{ row.newName || '（空文件名）' }}
            </span>
            <span v-if="row.duplicate" class="chip chip-warning">重名</span>
          </li>
        </ul>

        <p v-if="previews.length > 0 && state.roster && state.roster.rows.length > previews.length" class="faint tiny">
          仅显示前 {{ previews.length }} 行，共 {{ state.roster.rows.length }} 行。
        </p>
      </section>
    </template>

    <template #footer>
      <div class="footer-left">
        <span v-if="!hasField" class="chip chip-warning">格式中至少需要一个字段</span>
        <span v-else-if="duplicateCount > 0" class="chip chip-warning">{{ duplicateCount }} 组重名，可在第 5 步手动区分</span>
        <span v-else class="chip chip-success">格式已就绪</span>
      </div>
      <div class="footer-right">
        <button type="button" class="btn btn-ghost" :disabled="fields.length === 0" @click="resetToDefault">
          重置为默认
        </button>
      </div>
    </template>
  </StepPanel>
</template>

<style scoped>
.empty {
  padding: var(--space-6);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  text-align: center;
}

.empty p:first-child {
  font-weight: 600;
}

.empty.small {
  padding: var(--space-4);
}

.builder {
  display: flex;
  flex-direction: column;
  gap: var(--space-3);
}

.palette {
  display: flex;
  flex-direction: column;
  gap: var(--space-3);
  padding: var(--space-3) var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface);
}

.palette-group {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.palette-label {
  font-size: 12px;
  font-weight: 600;
  color: var(--text-muted);
}

.palette-items {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  align-items: center;
}

.palette-btn {
  max-width: 190px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  padding: 5px 10px;
  border: 1px solid var(--border);
  border-radius: 999px;
  background: var(--surface-muted);
  color: var(--text);
  font-size: 12.5px;
  cursor: pointer;
  transition: background-color 140ms ease, border-color 140ms ease, color 140ms ease;
}

.palette-btn:hover {
  border-color: var(--accent);
  background: var(--accent-softer);
  color: var(--accent);
}

/* 关键字列名可能很长：限宽 + 省略号，不要把整行撑满 */
.field-btn {
  max-width: 160px;
  font-weight: 550;
}

.sep-btn {
  font-family: var(--font-mono);
  min-width: 38px;
}

.sep-preview {
  white-space: pre;
}

.custom-sep {
  display: flex;
  align-items: center;
  gap: 6px;
  margin-top: 6px;
}

.palette-ghost {
  opacity: 0.4;
  border-style: dashed;
}

.custom-sep .field {
  width: 90px;
  padding: 5px 10px;
  font-size: 12.5px;
}

.preview {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
}

.preview-head {
  display: flex;
  align-items: baseline;
  justify-content: space-between;
  gap: var(--space-2);
}

.section-title {
  font-size: 13px;
  font-weight: 650;
  color: var(--text-muted);
}

.preview-list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.preview-item {
  display: flex;
  align-items: center;
  gap: var(--space-2);
  padding: 7px 10px;
  border-radius: var(--radius-sm);
  background: var(--surface-muted);
  font-size: 13px;
}

.preview-index {
  width: 22px;
  flex: none;
  color: var(--text-faint);
  font-variant-numeric: tabular-nums;
  font-size: 11.5px;
}

.preview-name {
  font-family: var(--font-mono);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.preview-name.duplicate {
  color: var(--warning);
}

.tiny {
  font-size: 11.5px;
}

.footer-left,
.footer-right {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}
</style>
