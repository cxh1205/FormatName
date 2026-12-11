<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref } from 'vue'
import StepPanel from '../StepPanel.vue'
import FormatDraggable from '../FormatDraggable.vue'
import { useFormatBuilder } from '../../composables/useFormatBuilder'
import { headerLabel, useI18n } from '../../i18n'

const { t } = useI18n()
import { useWorkflow } from '../../composables/useWorkflow'
import { illegalCharsIn, illegalCharsLabel } from '../../lib/ui/filename'

const {
  fields,
  paletteFields,
  columnIssueList,
  fieldIssueMessages,
  segments,
  separators,
  formatLabel,
  hasField,
  previews,
  duplicateCount,
  ensureDefaults,
  addField,
  addSeparator,
  insertSegment,
  removeSegment,
  reorder,
  resetToDefault,
} = useFormatBuilder()

const { state } = useWorkflow()
const customSeparator = ref('')

/** 核心只返回码与数据，界面在这里拼装提示文案。 */
function issueText(issue: { invalidCells: number; chars: string[] }): string {
  return t('该列有 {count} 个单元格包含文件名不支持的字符：{chars}', {
    count: issue.invalidCells,
    chars: illegalCharsLabel(issue.chars),
  })
}

/** 自定义分隔符里是否含文件名不支持的字符。 */
const customSeparatorChars = computed(() => illegalCharsIn(customSeparator.value))
const customSeparatorInvalid = computed(() => customSeparatorChars.value.length > 0)
const customSeparatorMessage = computed(() =>
  customSeparatorInvalid.value
    ? t('文件名不支持这些字符：{chars}', { chars: illegalCharsLabel(customSeparatorChars.value) })
    : '',
)

interface PaletteItem {
  id: string
  kind: 'field' | 'separator'
  value: string
  label: string
}

/** 编排区可拖入的字段：花名册的全部表头。 */
const fieldPalette = computed<PaletteItem[]>(() =>
  paletteFields.value.map((header) => ({
    id: `field:${header}`,
    kind: 'field',
    value: header,
    label: header,
  })),
)

const separatorPalette = computed<PaletteItem[]>(() =>
  separators.map((separator) => ({
    id: `sep:${separator}`,
    kind: 'separator',
    value: separator,
    label: separator === ' ' ? '空格' : separator,
  })),
)

/** 调色板拖拽期间抑制 click，避免「拖一下加两个」。 */
const paletteDragging = ref(false)

interface PaletteDrag {
  kind: 'field' | 'separator'
  value: string
  label: string
  startX: number
  startY: number
  x: number
  y: number
  active: boolean
}

const paletteDrag = ref<PaletteDrag | null>(null)
const dropIndex = ref<number | null>(null)

function addFieldByClick(value: string): void {
  if (paletteDragging.value) return
  addField(value)
}

function addSeparatorByClick(value: string): void {
  if (paletteDragging.value) return
  addSeparator(value)
}

/**
 * 自己实现调色板拖拽：Sortable 的跨列表 clone 在 Windows WebView2 下不稳定，
 * 这里用 pointer 事件 + 落点计算，行为和 Web / 桌面保持一致。
 */
function startPaletteDrag(event: PointerEvent, item: PaletteItem): void {
  if (event.button !== 0) return
  paletteDrag.value = {
    kind: item.kind,
    value: item.value,
    label: item.label,
    startX: event.clientX,
    startY: event.clientY,
    x: event.clientX,
    y: event.clientY,
    active: false,
  }
  window.addEventListener('pointermove', onPalettePointerMove)
  window.addEventListener('pointerup', onPalettePointerUp, { once: true })
  window.addEventListener('pointercancel', cancelPaletteDrag, { once: true })
}

function onPalettePointerMove(event: PointerEvent): void {
  const drag = paletteDrag.value
  if (!drag) return
  const dx = event.clientX - drag.startX
  const dy = event.clientY - drag.startY
  if (!drag.active && Math.hypot(dx, dy) < 4) return

  drag.active = true
  paletteDragging.value = true
  drag.x = event.clientX
  drag.y = event.clientY
  dropIndex.value = resolveDropIndex(event.clientX, event.clientY)
  if (event.cancelable) event.preventDefault()
}

/** 根据指针位置算出插入下标；不在编排区内返回 null。 */
function resolveDropIndex(x: number, y: number): number | null {
  const list = document.querySelector<HTMLElement>('.segment-list')
  if (!list) return null
  const rect = list.getBoundingClientRect()
  if (x < rect.left || x > rect.right || y < rect.top || y > rect.bottom) return null

  const items = [...list.querySelectorAll<HTMLElement>('.segment')]
  for (let index = 0; index < items.length; index += 1) {
    const itemRect = items[index].getBoundingClientRect()
    const beforeThisRow = y < itemRect.top
    const beforeCenter = y <= itemRect.bottom && x < itemRect.left + itemRect.width / 2
    if (beforeThisRow || beforeCenter) return index
  }
  return items.length
}

/** 插入后用 FLIP 让原有段平滑避让（与拖拽的 180ms 保持一致）。 */
async function insertWithAnimation(
  item: { kind: 'field' | 'separator'; value: string },
  index: number,
): Promise<void> {
  const list = document.querySelector<HTMLElement>('.segment-list')
  const previous = new Map<HTMLElement, DOMRect>()
  if (list) {
    for (const element of list.querySelectorAll<HTMLElement>('.segment')) {
      previous.set(element, element.getBoundingClientRect())
    }
  }

  insertSegment(item.kind, item.value, index)
  await nextTick()
  if (!list) return

  const raf =
    typeof requestAnimationFrame === 'function'
      ? requestAnimationFrame
      : (callback: FrameRequestCallback) => window.setTimeout(callback, 0)

  for (const [element, before] of previous) {
    if (!element.isConnected) continue
    const after = element.getBoundingClientRect()
    const dx = before.left - after.left
    const dy = before.top - after.top
    if (dx === 0 && dy === 0) continue

    element.style.transition = 'none'
    element.style.transform = `translate(${dx}px, ${dy}px)`
    raf(() => {
      element.style.transition = 'transform var(--drag-duration) var(--step-easing)'
      element.style.transform = ''
      window.setTimeout(() => {
        element.style.transition = ''
      }, 220)
    })
  }
}

function onPalettePointerUp(event: PointerEvent): void {
  const drag = paletteDrag.value
  cleanupPaletteDrag()
  if (drag?.active) {
    const index = resolveDropIndex(event.clientX, event.clientY)
    if (index !== null) void insertWithAnimation(drag, index)
    window.setTimeout(() => {
      paletteDragging.value = false
    }, 0)
  }
}

function cancelPaletteDrag(): void {
  cleanupPaletteDrag()
  paletteDragging.value = false
}

function cleanupPaletteDrag(): void {
  window.removeEventListener('pointermove', onPalettePointerMove)
  window.removeEventListener('pointerup', onPalettePointerUp)
  window.removeEventListener('pointercancel', cancelPaletteDrag)
  paletteDrag.value = null
  dropIndex.value = null
}

onBeforeUnmount(cleanupPaletteDrag)

onMounted(ensureDefaults)

function addCustom(): void {
  const value = customSeparator.value
  if (value.trim() === '' || customSeparatorInvalid.value) return
  addSeparator(value)
  customSeparator.value = ''
}
</script>

<template>
<StepPanel :index="3" :title="t('排新格式')" :hint="t('拖拽编排命名格式，分隔符是独立元素')">
    <template #aside>
      <span class="chip chip-accent">{{ formatLabel || t('空格式') }}</span>
    </template>

    <div v-if="paletteFields.length === 0" class="empty">
      <p>{{ t('花名册还没有表头') }}</p>
      <p class="faint">{{ t('请回到第 1 步重新解析花名册。') }}</p>
    </div>

    <template v-else>
      <section class="builder">
        <FormatDraggable
          :segments="segments"
          :issues="fieldIssueMessages"
          :drop-active="dropIndex !== null"
          @update:segments="reorder"
          @remove="removeSegment"
        />

        <div class="palette">
          <div class="palette-group">
            <p class="palette-label">{{ t('字段（拖到上方任意位置，点击则加到末尾）') }}</p>
            <div class="palette-items">
              <button
                v-for="item in fieldPalette"
                :key="item.id"
                type="button"
                class="palette-btn field-btn"
                :class="{ invalid: fieldIssueMessages[item.value] }"
                :title="fieldIssueMessages[item.value] ?? t('拖入或点击添加字段「{value}」', { value: headerLabel(item.value) })"
                @pointerdown="startPaletteDrag($event, item)"
                @click="addFieldByClick(item.value)"
              >
                + {{ headerLabel(item.value) }}
              </button>
            </div>
          </div>

          <div class="palette-group">
            <p class="palette-label">{{ t('分隔符（拖到上方任意位置，点击则加到末尾）') }}</p>
            <div class="palette-items">
              <button
                v-for="item in separatorPalette"
                :key="item.id"
                type="button"
                class="palette-btn sep-btn"
                :title="t('拖入或点击添加分隔符「{value}」', { value: item.value })"
                @pointerdown="startPaletteDrag($event, item)"
                @click="addSeparatorByClick(item.value)"
              >
                <span class="sep-preview">{{ t(item.label) }}</span>
              </button>
            </div>
            <div class="custom-sep">
              <input
                v-model="customSeparator"
                class="field"
                :class="{ invalid: customSeparatorInvalid }"
                type="text"
                maxlength="8"
                :placeholder="t('自定义')"
                :aria-label="t('自定义分隔符')"
                :title="customSeparatorMessage"
                @keydown.enter.prevent="addCustom"
              />
              <button
                type="button"
                class="btn btn-sm"
                :class="{ 'btn-danger': customSeparatorInvalid }"
                :disabled="customSeparator.trim() === '' || customSeparatorInvalid"
                :title="customSeparatorInvalid ? customSeparatorMessage : t('添加自定义分隔符')"
                @click="addCustom"
              >
                {{ t('添加') }}
              </button>
            </div>
            <p v-if="customSeparatorInvalid" class="sep-error" role="alert">
              ⚠ {{ customSeparatorMessage }}，{{ t('请换一个字符') }}
            </p>
          </div>
        </div>

        <div v-if="columnIssueList.length > 0" class="column-warning" role="alert">
          <p class="column-warning-title">⚠ {{ t('花名册里有文件名不支持的字符') }}</p>
          <ul>
            <li v-for="issue in columnIssueList" :key="issue.header">
              <strong>{{ headerLabel(issue.header) }}</strong>：{{ issueText(issue) }}（{{ t('生成的名字会自动去掉它们') }}）
            </li>
          </ul>
        </div>
      </section>

      <section class="preview">
        <header class="preview-head">
          <h3 class="section-title">{{ t('实时预览') }}</h3>
          <span class="faint tiny">{{ t('扩展名保持不变，这里只显示主名') }}</span>
        </header>

        <div v-if="previews.length === 0" class="empty small">
          <p class="faint">{{ t('花名册没有数据行，无法预览。') }}</p>
        </div>

        <ul v-else class="preview-list">
          <li v-for="row in previews" :key="row.index" class="preview-item">
            <span class="preview-index">{{ row.index + 1 }}</span>
            <span class="preview-name" :class="{ duplicate: row.duplicate }">
              {{ row.newName || t('（空文件名）') }}
            </span>
            <span v-if="row.duplicate" class="chip chip-warning">{{ t('重名') }}</span>
          </li>
        </ul>

        <p v-if="previews.length > 0 && state.roster && state.roster.rows.length > previews.length" class="faint tiny">
          {{ t('仅显示前 {shown} 行，共 {total} 行。', { shown: previews.length, total: state.roster.rows.length }) }}
        </p>
      </section>
    </template>

    <template #footer>
      <div class="footer-left">
        <span v-if="!hasField" class="chip chip-warning">{{ t('格式中至少需要一个字段') }}</span>
        <span v-else-if="duplicateCount > 0" class="chip chip-warning">
          {{ t('{count} 组重名，可在第 5 步手动区分', { count: duplicateCount }) }}
        </span>
        <span v-else class="chip chip-success">{{ t('格式已就绪') }}</span>
      </div>
      <div class="footer-right">
        <button type="button" class="btn btn-ghost" :disabled="fields.length === 0" @click="resetToDefault">
          {{ t('重置为默认') }}
        </button>
      </div>
    </template>

    <!-- 拖动调色板时跟随指针的浮层 -->
    <Teleport to="body">
      <div
        v-if="paletteDrag?.active"
        class="palette-drag-ghost"
        :style="{ left: `${paletteDrag.x}px`, top: `${paletteDrag.y}px` }"
      >
        {{ paletteDrag.kind === 'field' ? `+ ${paletteDrag.label}` : paletteDrag.label }}
      </div>
    </Teleport>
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
  cursor: grab;
  touch-action: none;
  transition: background-color 140ms ease, border-color 140ms ease, color 140ms ease;
}

.palette-btn:active {
  cursor: grabbing;
}

/* 跟随指针的拖拽浮层 */
.palette-drag-ghost {
  position: fixed;
  z-index: 90;
  padding: 6px 12px;
  border: 1px solid color-mix(in srgb, var(--accent) 55%, transparent);
  border-radius: 999px;
  background: var(--surface);
  color: var(--accent);
  font-size: 12.5px;
  font-weight: 650;
  box-shadow: var(--shadow-pop);
  transform: translate(-50%, -140%);
  pointer-events: none;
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

/* 该列含非法文件名字符：字段按钮标红，悬停显示原因 */
.palette-btn.invalid {
  border-color: var(--danger);
  background: var(--danger-soft);
  color: var(--danger);
}

.sep-error {
  margin-top: 4px;
  color: var(--danger);
  font-size: 12px;
}

.column-warning {
  padding: var(--space-3);
  border: 1px solid color-mix(in srgb, var(--danger) 30%, transparent);
  border-radius: var(--radius-md);
  background: var(--danger-soft);
  font-size: 12.5px;
}

.column-warning-title {
  font-weight: 650;
  color: var(--danger);
}

.column-warning ul {
  margin: 6px 0 0;
  padding-left: 18px;
  display: flex;
  flex-direction: column;
  gap: 3px;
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
