<script setup lang="ts">
import { computed, ref } from 'vue'
import StepPanel from '../StepPanel.vue'
import { useRoster } from '../../composables/useRoster'
import { resetWorkflow } from '../../composables/useWorkflow'
import { findColumnIssues, illegalCharsIn, illegalCharsLabel } from '../../lib/ui/filename'
import { headerLabel, useI18n } from '../../i18n'

const { t } = useI18n()

const {
  error,
  busy,
  fileName,
  hasHeader,
  sourceLabel,
  isLocalTable,
  headers,
  rowCount,
  previewTable,
  loadFile,
  loadCsvText,
  loadClipboard,
  toggleHeader,
  confirm,
  resetParsed,
  candidateRoster,
} = useRoster()

const csvText = ref('')
const dragActive = ref(false)
const fileInput = ref<HTMLInputElement | null>(null)

/** CSV 输入框的示例：跟着语言走，别在英文界面里摆一段中文样例。 */
const csvSample = computed(() => `${t('姓名,学号,班级')}\n${t('张三,01,三班')}`)

/** 表头 → 该列非法字符提示，用于把整列标红。 */
const columnIssues = computed(() => findColumnIssues(candidateRoster.value))

function headerIssue(header: string): string {
  const issue = columnIssues.value.get(header)
  if (!issue) return ''
  return t('该列有 {count} 个单元格包含文件名不支持的字符：{chars}', {
    count: issue.invalidCells,
    chars: illegalCharsLabel(issue.chars),
  })
}

/** 单元格里出现的非法字符提示；没有问题时返回空串。 */
function cellIssue(cell: string): string {
  const chars = illegalCharsIn(cell)
  return chars.length > 0 ? t('包含文件名不支持的字符：{chars}', { chars: illegalCharsLabel(chars) }) : ''
}

function onFileChange(event: Event): void {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  if (file) void loadFile(file)
  input.value = ''
}

function onDrop(event: DragEvent): void {
  dragActive.value = false
  const file = event.dataTransfer?.files?.[0]
  if (file) void loadFile(file)
}

function parseCsv(): void {
  loadCsvText(csvText.value)
}

/** Excel 粘贴：优先 html，浏览器给了 html 就用 DOM 还原列位。 */
function onExcelPaste(event: ClipboardEvent): void {
  const html = event.clipboardData?.getData('text/html') ?? ''
  const text = event.clipboardData?.getData('text/plain') ?? ''
  if (html.trim() === '' && text.trim() === '') return
  event.preventDefault()
  loadClipboard(html, text)
}

function restart(): void {
  resetParsed()
  void resetWorkflow()
}
</script>

<template>
<StepPanel :index="1" :title="t('传花名册')" :hint="t('上传表格或粘贴花名册，确认表头')">
    <template #aside>
      <span v-if="isLocalTable || previewTable.length" class="chip chip-accent">
        {{ t(sourceLabel) }} · {{ t('{rows} 行 · {cols} 列', { rows: rowCount, cols: headers.length }) }}
      </span>
    </template>

    <div class="sources">
      <!-- 方式一：上传文件 -->
      <section
        class="source card-flat"
        :class="{ dragging: dragActive }"
        @dragover.prevent="dragActive = true"
        @dragleave.prevent="dragActive = false"
        @drop.prevent="onDrop"
      >
        <h3>{{ t('上传文件') }}</h3>
        <p class="muted">{{ t('支持 .xlsx / .xls / .csv 表格文件，也可以直接把文件拖进来。') }}</p>
        <input
          ref="fileInput"
          type="file"
          accept=".xlsx,.xls,.csv"
          class="hidden-input"
          @change="onFileChange"
        />
        <button type="button" class="btn btn-primary" :disabled="busy" @click="fileInput?.click()">
          {{ busy ? t('解析中…') : t('选择文件') }}
        </button>
        <p v-if="fileName" class="file-name faint" :title="fileName">{{ fileName }}</p>
      </section>

      <!-- 方式二：粘贴 CSV -->
      <section class="source card-flat">
        <h3>{{ t('粘贴 CSV') }}</h3>
        <p class="muted">{{ t('逗号、制表符、分号都能识别，带引号的字段也能正确解析。') }}</p>
        <textarea
          v-model="csvText"
          class="field"
          rows="4"
          :placeholder="csvSample"
          spellcheck="false"
        />
        <button type="button" class="btn btn-primary" @click="parseCsv" :disabled="!csvText.trim()">{{ t('解析 CSV') }}</button>
      </section>

      <!-- 方式三：粘贴 Excel 内容 -->
      <section class="source card-flat">
        <h3>{{ t('粘贴 Excel 内容') }}</h3>
        <p class="muted">{{ t('在 Excel 里选中区域后复制，直接在本区域按 Ctrl+V。') }}</p>
        <div class="paste-zone" tabindex="0" role="button" @paste="onExcelPaste">
          <span class="paste-hint">{{ t('点这里，然后按 Ctrl / Cmd + V 粘贴') }}</span>
        </div>
        <p class="faint tiny">{{ t('优先读取剪贴板里的 HTML 表格，保留原有行列；拿不到表格时按纯文本解析。') }}</p>
      </section>
    </div>

    <p v-if="error" class="alert" role="alert">{{ error }}</p>

    <section v-if="previewTable.length" class="preview">
      <header class="preview-head">
        <label class="header-toggle">
          <input type="checkbox" :checked="hasHeader" @change="toggleHeader" />
          {{ t('首行是表头') }}
        </label>
        <span class="faint tiny">{{ t('共 {rows} 行 · {cols} 列', { rows: rowCount, cols: headers.length }) }}</span>
      </header>

      <div class="table-wrap">
        <table class="preview-table">
          <thead v-if="hasHeader">
            <tr>
              <th
                v-for="(header, index) in headers"
                :key="index"
                scope="col"
                :class="{ invalid: headerIssue(header) !== '' }"
                :title="headerIssue(header)"
              >
                {{ headerLabel(header) }}
              </th>
            </tr>
          </thead>
          <tbody>
            <tr
              v-for="(row, rowIndex) in previewTable.slice(hasHeader ? 1 : 0)"
              :key="rowIndex"
            >
              <td
                v-for="(cell, cellIndex) in row"
                :key="cellIndex"
                :class="{ invalid: cellIssue(cell) !== '' }"
                :title="cellIssue(cell)"
              >
                {{ cell }}
              </td>
            </tr>
          </tbody>
        </table>
      </div>
    </section>

    <template #footer>
      <div class="footer-left">
        <span v-if="previewTable.length" class="chip chip-success">{{ t('已解析 {rows} 行数据', { rows: rowCount }) }}</span>
        <span v-else class="faint">{{ t('还没有解析出花名册') }}</span>
      </div>
      <div class="footer-right">
        <button type="button" class="btn btn-ghost" @click="restart">{{ t('清空重来') }}</button>
        <button type="button" class="btn btn-primary" :disabled="!previewTable.length" @click="confirm">
          {{ t('使用这份花名册') }}
        </button>
      </div>
    </template>
  </StepPanel>
</template>

<style scoped>
.sources {
  display: grid;
  grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
  gap: var(--space-3);
}

.card-flat {
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  gap: var(--space-2);
  padding: var(--space-4);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface-muted);
  transition: border-color 140ms ease, background-color 140ms ease;
}

.card-flat.dragging {
  border-color: var(--accent);
  background: var(--accent-softer);
}

.card-flat h3 {
  font-size: 14px;
}

.card-flat p {
  font-size: 12.5px;
  line-height: 1.5;
}

.card-flat textarea {
  min-height: 92px;
  font-size: 13px;
}

.card-flat .btn {
  margin-top: auto;
  width: 100%;
}

.hidden-input {
  display: none;
}

.file-name {
  max-width: 100%;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 12px;
}

.paste-zone {
  display: grid;
  place-items: center;
  width: 100%;
  min-height: 92px;
  padding: var(--space-3);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-sm);
  background: var(--surface);
  color: var(--text-muted);
  font-size: 12.5px;
  text-align: center;
  cursor: pointer;
  transition: border-color 140ms ease, color 140ms ease;
}

.paste-zone:hover,
.paste-zone:focus-visible {
  border-color: var(--accent);
  color: var(--text);
}

.tiny {
  font-size: 11.5px;
}

.alert {
  padding: 8px 12px;
  border-radius: var(--radius-sm);
  border: 1px solid color-mix(in srgb, var(--danger) 30%, transparent);
  background: var(--danger-soft);
  color: var(--danger);
  font-size: 13px;
}

.preview {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
}

.preview-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-3);
}

.header-toggle {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  font-size: 13px;
  cursor: pointer;
}

.header-toggle input {
  accent-color: var(--accent);
}

.table-wrap {
  max-height: 360px;
  overflow: auto;
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  /* 表头吸在容器顶部，但不能盖住底部的操作栏 */
  isolation: isolate;
}

.preview-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 13px;
}

.preview-table th,
.preview-table td {
  padding: 7px 10px;
  border-bottom: 1px solid var(--border);
  text-align: left;
  white-space: nowrap;
  max-width: 240px;
  overflow: hidden;
  text-overflow: ellipsis;
}

.preview-table th {
  position: sticky;
  top: 0;
  background: var(--surface-muted);
  font-weight: 600;
  color: var(--text-muted);
  z-index: 2;
}

/* 含文件名不支持字符的列与单元格：红色高亮，悬停看原因 */
.preview-table th.invalid {
  color: var(--danger);
}

.preview-table td.invalid {
  color: var(--danger);
  background: var(--danger-soft);
  font-weight: 600;
}

.preview-table tr:last-child td {
  border-bottom: 0;
}

.footer-left,
.footer-right {
  display: flex;
  align-items: center;
  gap: var(--space-2);
}
</style>
