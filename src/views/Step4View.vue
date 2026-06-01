<script setup lang="ts">
import { ref, computed, nextTick } from 'vue'
import { useRouter } from 'vue-router'
import { useWorkflowStore } from '@/stores/workflow'
import { getDefaultConnectors } from '@/utils/nameBuilder'
import type { NamingSegment } from '@/types'

const router = useRouter()
const store = useWorkflowStore()

/** 所有表格列（均可用于构建文件名） */
const allColumns = computed(() => store.tableData?.columns ?? [])

/** 构建区中的命名段 */
const segments = ref<NamingSegment[]>([...store.namingSegments])

/** 默认连接符 */
const defaultConnectors = getDefaultConnectors()

/** 自定义连接符输入 */
const customConnectorInput = ref('')

/** 自定义文本输入 */
const customText = ref('')

/** 拖拽状态 */
const dragItem = ref<NamingSegment | null>(null)
const dragOverIndex = ref<number | null>(null)

/** 预览数据（第一行） */
const previewData = computed(() => {
  if (!store.tableData || store.tableData.rows.length === 0) return null
  return store.tableData.rows[0]
})

/** 预览文件名 */
const previewName = computed(() => {
  if (!previewData.value || segments.value.length === 0) return '请添加关键词或连接符'
  return segments.value
    .map((seg) => {
      if (seg.type === 'connector' || seg.type === 'custom') return seg.value
      const col = allColumns.value.find((c) => c.id === seg.value)
      if (col && previewData.value) {
        const colIdx = store.tableData!.columns.indexOf(col)
        return previewData.value[colIdx] ?? ''
      }
      return ''
    })
    .join('') || '预览区域为空'
})

/** 示例原始文件名 */
const sampleFileName = computed(() => {
  if (store.fileEntries.length > 0) return store.fileEntries[0]!.originalName
  return '暂无'
})

/* ==================== 拖拽逻辑 ==================== */
function onDragStart(seg: NamingSegment, e: DragEvent) {
  dragItem.value = seg
  if (e.dataTransfer) {
    e.dataTransfer.effectAllowed = 'move'
    e.dataTransfer.setData('text/plain', seg.id)
  }
}

function onDragOver(index: number, e: DragEvent) {
  e.preventDefault()
  e.dataTransfer!.dropEffect = 'move'
  dragOverIndex.value = index
}

function onDragLeave() {
  dragOverIndex.value = null
}

function onDrop(index: number, e: DragEvent) {
  e.preventDefault()
  dragOverIndex.value = null

  // 从左侧面板拖入新段
  const rawData = e.dataTransfer?.getData('text/plain')
  if (rawData && rawData !== dragItem.value?.id) {
    // 从外部拖入（关键词/连接符）
    if (rawData.startsWith('kw_')) {
      const col = allColumns.value.find((c) => 'kw_' + c.id === rawData)
      if (col) {
        segments.value.splice(index, 0, {
          id: `seg_${Date.now()}_${Math.random()}`,
          type: 'keyword',
          label: col.name,
          value: col.id,
        })
      }
    } else if (rawData.startsWith('conn_')) {
      const conn = defaultConnectors.find((c) => c.id === rawData)
      if (conn) {
        segments.value.splice(index, 0, { ...conn, id: `seg_${Date.now()}_${Math.random()}` })
      } else {
        // 自定义连接符
        segments.value.splice(index, 0, {
          id: `seg_${Date.now()}_${Math.random()}`,
          type: 'connector',
          label: rawData,
          value: rawData,
        })
      }
    }
    return
  }

  // 构建区内部排序
  if (!dragItem.value) return

  const oldIndex = segments.value.findIndex((s) => s.id === dragItem.value!.id)
  if (oldIndex === -1 || oldIndex === index) return

  const item = segments.value.splice(oldIndex, 1)[0]
  if (item) {
    segments.value.splice(index, 0, item)
  }
  dragItem.value = null
}

function onDragEnd() {
  dragItem.value = null
  dragOverIndex.value = null
}

/* ==================== 添加操作 ==================== */
/** 添加关键词到构建区 */
function addKeyword(colId: string) {
  const col = allColumns.value.find((c) => c.id === colId)
  if (!col) return
  segments.value.push({
    id: `seg_${Date.now()}_${Math.random()}`,
    type: 'keyword',
    label: col.name,
    value: col.id,
  })
}

/** 添加连接符 */
function addConnector(conn: NamingSegment) {
  segments.value.push({
    ...conn,
    id: `seg_${Date.now()}_${Math.random()}`,
  })
}

/** 添加自定义连接符 */
function addCustomConnector() {
  const val = customConnectorInput.value.trim()
  if (!val) return
  segments.value.push({
    id: `seg_${Date.now()}_${Math.random()}`,
    type: 'connector',
    label: val,
    value: val,
  })
  store.addCustomConnector(val)
  customConnectorInput.value = ''
}

/** 添加自定义文本 */
function addCustomText() {
  const val = customText.value.trim()
  if (!val) return
  segments.value.push({
    id: `seg_${Date.now()}_${Math.random()}`,
    type: 'custom',
    label: `"${val}"`,
    value: val,
  })
  customText.value = ''
}

/** 移除构建区中的段 */
function removeSegment(index: number) {
  segments.value.splice(index, 1)
}

/** 下一步 */
function goNext() {
  if (segments.value.length === 0) return
  store.setNamingSegments(segments.value)
  store.navigateToStep(5)
  router.push('/step5')
}
</script>

<template>
  <div class="step-page">
    <div class="page-header">
      <div class="header-badge">步骤 04</div>
      <h1 class="page-title">构建文件名</h1>
      <p class="page-desc">
        将关键词拖拽到构建区，添加连接符，编排新文件名的格式规则。
      </p>
    </div>

    <div class="builder-layout">
      <!-- 左侧：来源面板 -->
      <div class="source-panel">
        <!-- 关键词 -->
        <div class="source-section">
          <h4 class="source-title">表格字段</h4>
          <div class="source-items">
            <div
              v-for="col in allColumns"
              :key="col.id"
              class="source-item keyword-item"
              draggable="true"
              @dragstart="(e) => {
                e.dataTransfer!.setData('text/plain', 'kw_' + col.id);
                e.dataTransfer!.effectAllowed = 'copy';
              }"
              @dblclick="addKeyword(col.id)"
            >
              <span class="item-icon">▣</span>
              <span class="item-label">{{ col.name }}</span>
              <span class="item-hint">双击添加</span>
            </div>
          </div>
          <div v-if="allColumns.length === 0" class="source-empty">
            暂无表格数据，请返回步骤2导入
          </div>
        </div>

        <!-- 连接符 -->
        <div class="source-section">
          <h4 class="source-title">连接符号</h4>
          <div class="source-items">
            <div
              v-for="conn in defaultConnectors"
              :key="conn.id"
              class="source-item connector-item"
              draggable="true"
              @dragstart="(e) => {
                e.dataTransfer!.setData('text/plain', conn.id);
                e.dataTransfer!.effectAllowed = 'copy';
              }"
              @dblclick="addConnector(conn)"
            >
              <span class="conn-char">{{ conn.value === ' ' ? '␣' : conn.value }}</span>
              <span class="item-label">{{ conn.label }}</span>
              <span class="item-hint">双击添加</span>
            </div>
          </div>
        </div>

        <!-- 自定义连接符 -->
        <div class="source-section">
          <h4 class="source-title">自定义连接符</h4>
          <div class="custom-input-row">
            <input
              v-model="customConnectorInput"
              class="custom-input"
              placeholder="输入自定义连接符..."
              @keydown.enter="addCustomConnector"
            />
            <button class="btn-mini" @click="addCustomConnector">添加</button>
          </div>
          <!-- 已添加的自定义连接符 -->
          <div v-if="store.customConnectors.length > 0" class="custom-list">
            <span
              v-for="conn in store.customConnectors"
              :key="conn"
              class="custom-tag"
              draggable="true"
              @dragstart="(e) => {
                e.dataTransfer!.setData('text/plain', conn);
                e.dataTransfer!.effectAllowed = 'copy';
              }"
              @dblclick="addConnector({ id: '', type: 'connector', label: conn, value: conn })"
            >
              {{ conn }}
            </span>
          </div>
        </div>

        <!-- 自定义文本 -->
        <div class="source-section">
          <h4 class="source-title">自定义文本</h4>
          <div class="custom-input-row">
            <input
              v-model="customText"
              class="custom-input"
              placeholder="输入固定文本..."
              @keydown.enter="addCustomText"
            />
            <button class="btn-mini" @click="addCustomText">添加</button>
          </div>
        </div>
      </div>

      <!-- 右侧：构建区 + 预览 -->
      <div class="build-panel">
        <!-- 构建区 -->
        <div class="build-zone">
          <div class="build-zone-header">
            <h3 class="build-title">命名构建区</h3>
            <span class="build-hint">拖拽字段到此处，或双击左侧项添加</span>
          </div>

          <div
            class="build-drop-area"
            :class="{ 'drag-over': dragOverIndex !== null }"
            @dragover.prevent="dragOverIndex = -1"
            @dragleave="dragOverIndex = null"
            @drop.prevent="
              dragOverIndex = null;
              const rawData = ($event as DragEvent).dataTransfer?.getData('text/plain');
              if (rawData) {
                if (rawData.startsWith('kw_')) addKeyword(rawData.replace('kw_', ''));
                else if (rawData.startsWith('conn_')) {
                  const c = defaultConnectors.find(x => x.id === rawData);
                  if (c) addConnector(c);
                } else {
                  addConnector({ id: '', type: 'connector', label: rawData, value: rawData });
                }
              }
            "
          >
            <div v-if="segments.length === 0" class="build-empty">
              <span class="empty-icon">⟱</span>
              <span>将左侧的关键词或连接符拖拽到这里开始构建</span>
            </div>

            <div v-else class="build-segments">
              <div
                v-for="(seg, index) in segments"
                :key="seg.id"
                class="build-segment"
                :class="{
                  'seg-keyword': seg.type === 'keyword',
                  'seg-connector': seg.type === 'connector',
                  'seg-custom': seg.type === 'custom',
                  'drag-over-target': dragOverIndex === index,
                }"
                draggable="true"
                @dragstart="onDragStart(seg, $event)"
                @dragover="onDragOver(index, $event)"
                @dragleave="onDragLeave"
                @drop="onDrop(index, $event)"
                @dragend="onDragEnd"
              >
                <span class="seg-grip">⋮⋮</span>
                <span class="seg-label">{{ seg.label }}</span>
                <button class="seg-remove" @click="removeSegment(index)" title="移除">×</button>
              </div>
            </div>
          </div>
        </div>

        <!-- 预览区 -->
        <div class="preview-zone">
          <h4 class="preview-title">实时预览</h4>
          <div class="preview-card">
            <div class="preview-row-old">
              <span class="preview-label">原文件名</span>
              <span class="preview-value-old">{{ sampleFileName }}</span>
            </div>
            <div class="preview-arrow">→</div>
            <div class="preview-row-new">
              <span class="preview-label">新文件名</span>
              <span class="preview-value-new">{{ previewName }}</span>
            </div>
          </div>
          <p class="preview-note">
            预览使用表格第一行数据作为示例
          </p>
        </div>

        <!-- 操作栏 -->
        <div class="step-action-bar">
          <button
            class="btn-primary"
            :disabled="segments.length === 0"
            @click="goNext"
          >
            下一步 · 完成重命名
          </button>
        </div>
      </div>
    </div>
  </div>
</template>

<style scoped>
.step-page { max-width: 1200px; }

.page-header { margin-bottom: 24px; }
.header-badge {
  display: inline-block; font-size: 11px; font-weight: 600;
  color: #602f88; background: #f5f0fa;
  padding: 4px 10px; border-radius: 5px;
  letter-spacing: 0.6px; margin-bottom: 12px;
}
.page-title { font-size: 26px; font-weight: 700; color: #1a1d26; margin: 0 0 8px; letter-spacing: -0.5px; }
.page-desc { font-size: 14px; color: #5f6575; margin: 0; }

/* ==================== 构建器布局 ==================== */
.builder-layout {
  display: grid;
  grid-template-columns: 300px 1fr;
  gap: 24px;
  align-items: start;
}

@media (max-width: 1000px) {
  .builder-layout { grid-template-columns: 1fr; }
}

/* ==================== 来源面板 ==================== */
.source-panel {
  display: flex;
  flex-direction: column;
  gap: 16px;
}

.source-section {
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 10px;
  padding: 14px 16px;
  box-shadow: 0 1px 2px rgba(0,0,0,0.02);
}

.source-title {
  font-size: 12px;
  font-weight: 650;
  color: #949aab;
  text-transform: uppercase;
  letter-spacing: 0.5px;
  margin: 0 0 10px;
}

.source-items {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.source-item {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 8px 10px;
  border-radius: 7px;
  border: 1px solid #eef0f4;
  background: #fafbfc;
  cursor: grab;
  transition: all 0.12s ease;
  user-select: none;
}

.source-item:hover { border-color: #d4bde9; background: #faf8fd; }
.source-item:active { cursor: grabbing; }

.source-empty { font-size: 12.5px; color: #949aab; padding: 8px; text-align: center; }

.item-icon { font-size: 14px; color: #602f88; flex-shrink: 0; }
.item-label { font-size: 13px; color: #384252; font-weight: 500; flex: 1; }
.item-hint { font-size: 10.5px; color: #b0b7c3; }

.conn-char {
  width: 24px; height: 24px;
  display: flex; align-items: center; justify-content: center;
  background: #f5f0fa; color: #602f88;
  border-radius: 4px; font-size: 14px; font-weight: 700; flex-shrink: 0;
}

.custom-input-row {
  display: flex;
  gap: 8px;
}

.custom-input {
  flex: 1;
  padding: 7px 10px;
  border: 1px solid #e5e7ed;
  border-radius: 6px;
  font-size: 12.5px;
  color: #1a1d26;
  background: #fafbfc;
  outline: none;
  box-sizing: border-box;
}

.custom-input:focus { border-color: #602f88; box-shadow: 0 0 0 2px rgba(96,47,136,0.06); }

.btn-mini {
  padding: 7px 14px;
  font-size: 12px;
  font-weight: 550;
  color: #602f88;
  background: #f5f0fa;
  border: 1px solid #d4bde9;
  border-radius: 6px;
  cursor: pointer;
  white-space: nowrap;
}

.btn-mini:hover { background: #e8dbf5; }

.custom-list {
  display: flex;
  gap: 4px;
  flex-wrap: wrap;
  margin-top: 8px;
}

.custom-tag {
  font-size: 11.5px;
  padding: 4px 10px;
  background: #f5f0fa;
  color: #602f88;
  border-radius: 5px;
  cursor: grab;
  font-weight: 500;
}

/* ==================== 构建区 ==================== */
.build-panel {
  display: flex;
  flex-direction: column;
  gap: 20px;
}

.build-zone {
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
  overflow: hidden;
  box-shadow: 0 1px 3px rgba(0,0,0,0.03);
}

.build-zone-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 14px 20px;
  border-bottom: 1px solid #f2f3f7;
}

.build-title { font-size: 14px; font-weight: 650; color: #1a1d26; margin: 0; }
.build-hint { font-size: 11.5px; color: #949aab; }

.build-drop-area {
  min-height: 120px;
  padding: 20px;
  transition: background 0.15s ease;
}

.build-drop-area.drag-over { background: #faf8fd; }

.build-empty {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 8px;
  padding: 32px;
  border: 2px dashed #d0d5dd;
  border-radius: 10px;
  color: #949aab;
  font-size: 13.5px;
}

.empty-icon { font-size: 24px; }

.build-segments {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-wrap: wrap;
}

.build-segment {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 7px 10px;
  border-radius: 7px;
  cursor: grab;
  user-select: none;
  transition: all 0.12s ease;
  font-size: 13px;
}

.build-segment:active { cursor: grabbing; }

.seg-keyword {
  background: #f5f0fa;
  border: 1px solid #d4bde9;
  color: #602f88;
  font-weight: 550;
}

.seg-connector {
  background: #f0fdf4;
  border: 1px solid #bbf7d0;
  color: #166534;
  font-weight: 550;
  font-family: monospace;
}

.seg-custom {
  background: #eff6ff;
  border: 1px solid #bfdbfe;
  color: #1e40af;
  font-weight: 550;
}

.drag-over-target {
  box-shadow: 0 0 0 2px #602f88;
  transform: scale(1.03);
}

.seg-grip {
  font-size: 11px;
  color: inherit;
  opacity: 0.5;
  letter-spacing: -1px;
}

.seg-remove {
  width: 18px; height: 18px;
  border: none;
  background: rgba(0,0,0,0.08);
  border-radius: 50%;
  font-size: 12px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  color: inherit;
  opacity: 0.6;
  padding: 0;
}

.seg-remove:hover { opacity: 1; background: rgba(0,0,0,0.15); }

/* ==================== 预览区 ==================== */
.preview-zone { }

.preview-title {
  font-size: 12.5px;
  font-weight: 650;
  color: #949aab;
  text-transform: uppercase;
  letter-spacing: 0.5px;
  margin: 0 0 10px;
}

.preview-card {
  display: flex;
  align-items: center;
  gap: 16px;
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 10px;
  padding: 18px 20px;
  box-shadow: 0 1px 3px rgba(0,0,0,0.03);
}

.preview-row-old,
.preview-row-new {
  display: flex;
  flex-direction: column;
  gap: 4px;
  flex: 1;
  min-width: 0;
}

.preview-label {
  font-size: 10.5px;
  font-weight: 550;
  color: #949aab;
  text-transform: uppercase;
  letter-spacing: 0.3px;
}

.preview-value-old {
  font-size: 13.5px;
  font-family: monospace;
  color: #5f6575;
  padding: 6px 10px;
  background: #f8f9fb;
  border-radius: 5px;
  word-break: break-all;
  border: 1px solid #eef0f4;
}

.preview-value-new {
  font-size: 13.5px;
  font-family: monospace;
  color: #602f88;
  font-weight: 600;
  padding: 6px 10px;
  background: #faf8fd;
  border-radius: 5px;
  word-break: break-all;
  border: 1px solid #e8dbf5;
}

.preview-arrow {
  font-size: 20px;
  color: #b0b7c3;
  flex-shrink: 0;
}

.preview-note {
  font-size: 12px;
  color: #949aab;
  margin: 8px 0 0;
}

/* ==================== 操作栏 ==================== */
.step-action-bar {
  display: flex;
  justify-content: flex-end;
  padding-top: 4px;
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
</style>
