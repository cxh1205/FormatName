<script setup lang="ts">
import { ref, computed } from 'vue'
import { useRouter } from 'vue-router'
import { useWorkflowStore } from '@/stores/workflow'
import { parseCSV, parseJSON, parseMarkdownTable, parsePastedText, arrayToTableData } from '@/utils/tableParser'
import type { TableData, ImportTabType } from '@/types'

const router = useRouter()
const store = useWorkflowStore()

/** Tab 配置 */
const importTabs: { key: ImportTabType; label: string; desc: string }[] = [
  { key: 'file', label: '导入文件', desc: '支持 xlsx、xls、csv、json' },
  { key: 'paste', label: '粘贴表格', desc: '从 Excel/WPS 复制表格粘贴' },
  { key: 'markdown', label: '粘贴 MD 代码', desc: 'Markdown 表格格式' },
]

const activeTab = ref<ImportTabType>('file')

/** 文件导入 */
const dragOver = ref(false)
const fileName = ref('')
const parseError = ref('')

/** 粘贴表格 */
const pasteText = ref('')

/** Markdown */
const mdText = ref('')

/** 编辑表头 */
const editingHeaderId = ref<string | null>(null)
const editHeaderValue = ref('')

/** 表格数据 */
const localTableData = ref<TableData | null>(store.tableData)

/** 是否有表格数据 */
const hasData = computed(() => localTableData.value !== null && localTableData.value.rowCount > 0)

/** 列数 */
const colCount = computed(() => localTableData.value?.columns.length ?? 0)

/* ==================== 文件导入 ==================== */
function handleDragOver(e: DragEvent) {
  e.preventDefault()
  dragOver.value = true
}

function handleDragLeave() {
  dragOver.value = false
}

function handleDrop(e: DragEvent) {
  e.preventDefault()
  dragOver.value = false
  const file = e.dataTransfer?.files?.[0]
  if (file) processFile(file)
}

function handleFileSelect(e: Event) {
  const input = e.target as HTMLInputElement
  const file = input.files?.[0]
  if (file) processFile(file)
}

async function processFile(file: File) {
  parseError.value = ''
  fileName.value = file.name
  const ext = file.name.split('.').pop()?.toLowerCase()

  try {
    if (ext === 'csv') {
      const text = await file.text()
      const data = parseCSV(text)
      localTableData.value = arrayToTableData(data)
    } else if (ext === 'json') {
      const text = await file.text()
      const data = parseJSON(text)
      localTableData.value = arrayToTableData(data)
    } else if (ext === 'xlsx' || ext === 'xls') {
      // 动态导入 xlsx 库
      const XLSX = await import('xlsx')
      const buffer = await file.arrayBuffer()
      const workbook = XLSX.read(buffer, { type: 'array' })
      const sheetName = workbook.SheetNames[0]
      if (!sheetName) {
        parseError.value = '工作簿中没有找到工作表'
        return
      }
      const sheet = workbook.Sheets[sheetName]
      if (!sheet) {
        parseError.value = '无法读取工作表'
        return
      }
      const jsonData = XLSX.utils.sheet_to_json<string[]>(sheet, { header: 1 })
      if (jsonData.length === 0) {
        parseError.value = '工作表中没有数据'
        return
      }
      localTableData.value = arrayToTableData(jsonData as string[][])
    } else {
      parseError.value = `不支持的文件格式：.${ext}`
    }
  } catch (e) {
    parseError.value = `文件解析失败：${e instanceof Error ? e.message : '未知错误'}`
  }
}

/* ==================== 粘贴表格 ==================== */
function handlePaste(e: ClipboardEvent) {
  const clipboardData = e.clipboardData
  if (!clipboardData) return

  const text = clipboardData.getData('text/plain')
  if (!text.trim()) return

  // 按制表符和换行符解析
  pasteText.value = text
  try {
    const parsed = parsePastedText(text)
    localTableData.value = arrayToTableData(parsed)
    parseError.value = ''
  } catch (e) {
    parseError.value = `解析失败：${e instanceof Error ? e.message : '未知错误'}`
  }
}

/* ==================== Markdown ==================== */
function parseMd() {
  parseError.value = ''
  try {
    const tableData = parseMarkdownTable(mdText.value)
    localTableData.value = tableData
  } catch (e) {
    parseError.value = `解析失败：${e instanceof Error ? e.message : '未知错误'}`
  }
}

/* ==================== 表头编辑 ==================== */
function startEditHeader(columnId: string, currentName: string) {
  editingHeaderId.value = columnId
  editHeaderValue.value = currentName
}

function finishEditHeader(columnId: string) {
  if (editHeaderValue.value.trim() && localTableData.value) {
    store.updateColumnName(columnId, editHeaderValue.value.trim())
    localTableData.value = store.tableData
  }
  editingHeaderId.value = null
}

function checkDuplicateHeader(name: string, excludeId: string): boolean {
  if (!localTableData.value) return false
  return localTableData.value.columns.some(
    (c) => c.id !== excludeId && c.name.toLowerCase() === name.toLowerCase(),
  )
}

/* ==================== 下一步 ==================== */
function goNext() {
  if (!localTableData.value) return
  store.setTableData(localTableData.value)
  store.navigateToStep(3)
  router.push('/step3')
}
</script>

<template>
  <div class="step-page">
    <!-- 页面头部 -->
    <div class="page-header">
      <div class="header-badge">步骤 02</div>
      <h1 class="page-title">导入表格信息</h1>
      <p class="page-desc">
        导入包含文件信息的表格数据，用于后续批量构建新文件名。
      </p>
    </div>

    <!-- Import Tabs -->
    <div class="import-tabs">
      <button
        v-for="tab in importTabs"
        :key="tab.key"
        class="import-tab"
        :class="{ active: activeTab === tab.key }"
        @click="activeTab = tab.key"
      >
        <span class="tab-label-top">{{ tab.label }}</span>
        <span class="tab-desc">{{ tab.desc }}</span>
      </button>
    </div>

    <!-- Tab 内容 -->
    <div class="tab-content">
      <!-- 导入文件 -->
      <div v-if="activeTab === 'file'" class="import-file-area">
        <div
          class="drop-zone"
          :class="{ 'drag-over': dragOver }"
          @dragover="handleDragOver"
          @dragleave="handleDragLeave"
          @drop="handleDrop"
        >
          <div class="drop-icon">📄</div>
          <p class="drop-text">将文件拖拽到此处，或点击下方选择文件</p>
          <p class="drop-hint">支持 .xlsx、.xls、.csv、.json 格式</p>
          <label class="file-select-btn">
            选择文件
            <input type="file" accept=".xlsx,.xls,.csv,.json" class="hidden-input" @change="handleFileSelect" />
          </label>
        </div>
        <div v-if="fileName" class="file-info">
          <span class="file-name">{{ fileName }}</span>
        </div>
      </div>

      <!-- 粘贴表格 -->
      <div v-if="activeTab === 'paste'" class="paste-area">
        <div class="paste-hint">
          从 Excel 或 WPS 中复制表格数据，然后在下方文本框中按
          <kbd>Ctrl+V</kbd> 粘贴
        </div>
        <textarea
          v-model="pasteText"
          class="paste-textarea"
          placeholder="在此处粘贴表格内容..."
          rows="8"
          @paste="handlePaste"
        ></textarea>
      </div>

      <!-- Markdown -->
      <div v-if="activeTab === 'markdown'" class="md-area">
        <textarea
          v-model="mdText"
          class="paste-textarea"
          placeholder="粘贴 Markdown 表格代码...&#10;&#10;例如：&#10;| 姓名 | 部门 | 工号 |&#10;|---|---|---|&#10;| 张三 | 技术部 | 001 |"
          rows="8"
        ></textarea>
        <button class="btn-secondary" style="margin-top: 12px" @click="parseMd">
          解析 Markdown 表格
        </button>
      </div>
    </div>

    <!-- 错误提示 -->
    <div v-if="parseError" class="error-banner">
      <span class="error-icon">!</span>
      <span>{{ parseError }}</span>
      <button class="error-dismiss" @click="parseError = ''">×</button>
    </div>

    <!-- 表格展示区 -->
    <div v-if="hasData" class="table-section">
      <div class="table-section-header">
        <h3 class="table-section-title">
          表格数据
          <span class="table-stats">
            {{ colCount }} 列 · {{ localTableData!.rowCount }} 行
          </span>
        </h3>
        <span class="table-hint">点击表头可编辑列名</span>
      </div>

      <div class="table-wrapper">
        <table class="data-table">
          <thead>
            <tr>
              <th v-for="col in localTableData!.columns" :key="col.id" class="table-th">
                <div v-if="editingHeaderId === col.id" class="edit-header">
                  <input
                    v-model="editHeaderValue"
                    class="header-input"
                    :class="{ 'duplicate': checkDuplicateHeader(editHeaderValue, col.id) }"
                    @blur="finishEditHeader(col.id)"
                    @keydown.enter="finishEditHeader(col.id)"
                    @keydown.escape="editingHeaderId = null"
                    autofocus
                  />
                  <span v-if="checkDuplicateHeader(editHeaderValue, col.id)" class="duplicate-warn">
                    表头重复
                  </span>
                </div>
                <div v-else class="header-display" @click="startEditHeader(col.id, col.name)">
                  <span>{{ col.name }}</span>
                  <span class="edit-icon">✎</span>
                </div>
              </th>
            </tr>
          </thead>
          <tbody>
            <tr v-for="(row, ri) in localTableData!.rows.slice(0, 50)" :key="ri">
              <td v-for="col in localTableData!.columns" :key="col.id" class="table-td">
                {{ row[localTableData!.columns.indexOf(col)] ?? '' }}
              </td>
            </tr>
          </tbody>
        </table>
        <div v-if="localTableData!.rowCount > 50" class="table-more">
          仅显示前 50 行，共 {{ localTableData!.rowCount }} 行
        </div>
      </div>

      <!-- 操作栏 -->
      <div class="step-action-bar">
        <button
          class="btn-primary"
          :disabled="!hasData"
          @click="goNext"
        >
          下一步 · 选取关键词
        </button>
      </div>
    </div>

    <!-- 空状态 -->
    <div v-else class="empty-state">
      <p class="empty-text">尚未导入表格数据，请选择上方任意方式导入</p>
    </div>
  </div>
</template>

<style scoped>
.step-page { max-width: 1200px; }

.page-header { margin-bottom: 24px; }
.header-badge {
  display: inline-block;
  font-size: 11px;
  font-weight: 600;
  color: #602f88;
  background: #f5f0fa;
  padding: 4px 10px;
  border-radius: 5px;
  letter-spacing: 0.6px;
  margin-bottom: 12px;
}
.page-title { font-size: 26px; font-weight: 700; color: #1a1d26; margin: 0 0 8px; letter-spacing: -0.5px; }
.page-desc { font-size: 14px; color: #5f6575; margin: 0; }

/* ==================== Tabs ==================== */
.import-tabs {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 4px;
  background: #f1f3f7;
  border-radius: 10px;
  padding: 4px;
  margin-bottom: 20px;
}

.import-tab {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  padding: 12px 16px;
  border: none;
  background: transparent;
  border-radius: 7px;
  cursor: pointer;
  transition: all 0.15s ease;
}

.import-tab:hover { color: #1a1d26; }
.import-tab.active {
  background: #fff;
  box-shadow: 0 1px 3px rgba(0,0,0,0.06);
}

.tab-label-top { font-size: 13.5px; font-weight: 600; color: #1a1d26; }
.tab-desc { font-size: 11px; color: #949aab; font-weight: 450; }

/* ==================== 文件导入区 ==================== */
.drop-zone {
  border: 2px dashed #d0d5dd;
  border-radius: 12px;
  padding: 48px 24px;
  text-align: center;
  transition: all 0.2s ease;
  background: #fafbfc;
}

.drop-zone.drag-over {
  border-color: #602f88;
  background: #f5f0fa;
}

.drop-icon { font-size: 36px; margin-bottom: 12px; }
.drop-text { font-size: 14px; color: #384252; margin: 0 0 6px; font-weight: 500; }
.drop-hint { font-size: 12.5px; color: #949aab; margin: 0 0 16px; }

.file-select-btn {
  display: inline-block;
  padding: 8px 20px;
  font-size: 13px;
  font-weight: 550;
  color: #602f88;
  background: #f5f0fa;
  border: 1px solid #d4bde9;
  border-radius: 7px;
  cursor: pointer;
  transition: all 0.15s ease;
}

.file-select-btn:hover { background: #e8dbf5; }
.hidden-input { display: none; }

.file-info {
  margin-top: 12px;
  padding: 8px 14px;
  background: #f0fdf4;
  border: 1px solid #bbf7d0;
  border-radius: 7px;
}

.file-name { font-size: 13px; color: #16a34a; font-weight: 500; }

/* ==================== 粘贴区 ==================== */
.paste-hint {
  font-size: 13px;
  color: #5f6575;
  margin-bottom: 12px;
  line-height: 1.6;
}

.paste-hint kbd {
  padding: 2px 6px;
  font-size: 11.5px;
  background: #f1f3f7;
  border: 1px solid #d0d5dd;
  border-radius: 4px;
  font-family: inherit;
}

.paste-textarea {
  width: 100%;
  border: 1.5px solid #e5e7ed;
  border-radius: 10px;
  padding: 14px 16px;
  font-size: 13px;
  font-family: 'JetBrains Mono', monospace;
  line-height: 1.6;
  resize: vertical;
  background: #fafbfc;
  color: #1a1d26;
  transition: all 0.15s ease;
  box-sizing: border-box;
}

.paste-textarea:focus {
  outline: none;
  border-color: #9560bf;
  background: #fff;
  box-shadow: 0 0 0 3px rgba(96,47,136,0.08);
}

/* ==================== 错误提示 ==================== */
.error-banner {
  display: flex;
  align-items: center;
  gap: 10px;
  margin-top: 16px;
  padding: 12px 16px;
  background: #fef2f2;
  border: 1px solid #fecaca;
  border-radius: 8px;
  font-size: 13px;
  color: #dc2626;
}

.error-icon {
  width: 20px; height: 20px;
  border-radius: 50%;
  background: #dc2626;
  color: #fff;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 12px;
  font-weight: 700;
  flex-shrink: 0;
}

.error-dismiss {
  margin-left: auto;
  border: none;
  background: none;
  font-size: 18px;
  color: #dc2626;
  cursor: pointer;
  padding: 0 4px;
}

/* ==================== 表格 ==================== */
.table-section {
  margin-top: 24px;
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
  overflow: hidden;
  box-shadow: 0 1px 3px rgba(0,0,0,0.03);
}

.table-section-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 16px 20px;
  border-bottom: 1px solid #f2f3f7;
}

.table-section-title {
  font-size: 15px;
  font-weight: 650;
  color: #1a1d26;
  margin: 0;
}

.table-stats {
  font-size: 12px;
  color: #949aab;
  font-weight: 450;
  margin-left: 10px;
}

.table-hint {
  font-size: 11.5px;
  color: #949aab;
}

.table-wrapper {
  overflow-x: auto;
}

.data-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 13px;
}

.table-th {
  position: sticky;
  top: 0;
  background: #f8f9fb;
  border-bottom: 2px solid #e5e7ed;
  padding: 0;
  min-width: 100px;
  max-width: 250px;
}

.header-display {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  padding: 11px 14px;
  font-weight: 600;
  color: #384252;
  cursor: pointer;
  transition: background 0.1s ease;
}

.header-display:hover {
  background: #f1f3f7;
}

.edit-icon {
  font-size: 11px;
  color: #b0b7c3;
  opacity: 0;
  transition: opacity 0.1s ease;
}

.header-display:hover .edit-icon { opacity: 1; }

.edit-header {
  padding: 6px;
}

.header-input {
  width: 100%;
  padding: 6px 8px;
  border: 1.5px solid #602f88;
  border-radius: 5px;
  font-size: 13px;
  font-weight: 600;
  color: #1a1d26;
  background: #fff;
  outline: none;
  box-sizing: border-box;
}

.header-input.duplicate {
  border-color: #dc2626;
}

.duplicate-warn {
  font-size: 10.5px;
  color: #dc2626;
  padding: 2px 6px;
}

.table-td {
  padding: 10px 14px;
  border-bottom: 1px solid #f2f3f7;
  color: #384252;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  max-width: 250px;
}

.data-table tbody tr:hover {
  background: #fafbfc;
}

.table-more {
  text-align: center;
  padding: 12px;
  font-size: 12px;
  color: #949aab;
  background: #fafbfc;
  border-top: 1px solid #f2f3f7;
}

/* ==================== 空状态 ==================== */
.empty-state {
  margin-top: 24px;
  padding: 48px;
  text-align: center;
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
}

.empty-text { font-size: 14px; color: #949aab; margin: 0; }

/* ==================== 操作栏 ==================== */
.step-action-bar {
  display: flex;
  justify-content: flex-end;
  padding: 16px 20px;
  border-top: 1px solid #f2f3f7;
}

.btn-primary {
  padding: 10px 24px;
  font-size: 14px;
  font-weight: 600;
  color: #fff;
  background: #602f88;
  border: none;
  border-radius: 8px;
  cursor: pointer;
  transition: all 0.15s ease;
}

.btn-primary:hover:not(:disabled) {
  background: #7b3fb0;
  box-shadow: 0 2px 8px rgba(96,47,136,0.25);
}

.btn-primary:disabled { background: #d0d5dd; cursor: not-allowed; color: #949aab; }

.btn-secondary {
  padding: 8px 20px;
  font-size: 13px;
  font-weight: 550;
  color: #602f88;
  background: #f5f0fa;
  border: 1px solid #d4bde9;
  border-radius: 7px;
  cursor: pointer;
  transition: all 0.15s ease;
}

.btn-secondary:hover { background: #e8dbf5; }

@media (max-width: 700px) {
  .import-tabs { grid-template-columns: 1fr; }
}
</style>
