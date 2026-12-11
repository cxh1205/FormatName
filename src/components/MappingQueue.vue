<script setup lang="ts">
import { computed, onMounted, ref, watch } from 'vue'
import { normalizeForMatch } from '../lib/ui/text'
import { naturalSortBy } from '../lib/ui/text'
import { useAnalysis, type QueueEntry } from '../composables/useAnalysis'
import { useI18n } from '../i18n'

const { t } = useI18n()

const {
  roster,
  keywords,
  queue,
  pending,
  stats,
  rosterRows,
  assign,
  unassign,
  acceptSuggestion,
  autoAssign,
  resetMappings,
} = useAnalysis()

type Filter = 'all' | 'pending' | 'mapped'
/** 默认展示全部：待处理置顶，其余按文件管理器习惯自然排序。 */
const filter = ref<Filter>('all')
const selectedFile = ref<string | null>(null)
const search = ref('')
const customName = ref('')

onMounted(() => {
  autoAssign()
})

/** 先自然排序，再把待处理的整体提到最前面。 */
const sortedQueue = computed<QueueEntry[]>(() => {
  const sorted = naturalSortBy(queue.value, (entry) => entry.fileName)
  return [
    ...sorted.filter((entry) => entry.status !== 'mapped'),
    ...sorted.filter((entry) => entry.status === 'mapped'),
  ]
})

const visibleQueue = computed<QueueEntry[]>(() => {
  if (filter.value === 'mapped') return sortedQueue.value.filter((entry) => entry.status === 'mapped')
  if (filter.value === 'pending') return sortedQueue.value.filter((entry) => entry.status !== 'mapped')
  return sortedQueue.value
})

const selectedEntry = computed<QueueEntry | undefined>(() =>
  queue.value.find((entry) => entry.fileName === selectedFile.value),
)

const filteredRows = computed(() => {
  const needle = normalizeForMatch(search.value)
  if (needle === '') return rosterRows.value
  return rosterRows.value.filter(
    (row) =>
      normalizeForMatch(row.label).includes(needle) || normalizeForMatch(row.newName).includes(needle),
  )
})

function statusLabel(entry: QueueEntry): string {
  if (entry.status === 'mapped') return t('已映射')
  if (entry.status === 'duplicate') return t('需裁决')
  return t('未匹配')
}

function statusClass(entry: QueueEntry): string {
  if (entry.status === 'mapped') return 'chip-success'
  if (entry.status === 'duplicate') return 'chip-warning'
  return 'chip-danger'
}

function selectFile(fileName: string): void {
  selectedFile.value = selectedFile.value === fileName ? null : fileName
  customName.value = ''
}

/** 映射完成后自动跳到下一个待处理文件，减少点击。 */
function advanceSelection(): void {
  if (filter.value !== 'pending') return
  const next = pending.value[0]
  selectedFile.value = next ? next.fileName : null
}

function pickRow(rowIndex: number): void {
  const fileName = selectedFile.value
  if (!fileName) return
  assign(fileName, rowIndex)
  advanceSelection()
}

function useSuggestion(fileName: string): void {
  acceptSuggestion(fileName)
  if (selectedFile.value === fileName) advanceSelection()
}

function removeMapping(fileName: string): void {
  unassign(fileName)
}

function applyCustomName(): void {
  const fileName = selectedFile.value
  const value = customName.value.trim()
  if (!fileName || value === '') return
  assign(fileName, -1, value)
  customName.value = ''
  advanceSelection()
}

// 选中的文件被映射后从「待处理」里消失时，清掉选中态，避免右侧点了没反应。
watch(pending, (list) => {
  if (filter.value !== 'pending') return
  if (selectedFile.value && !list.some((entry) => entry.fileName === selectedFile.value)) {
    selectedFile.value = null
  }
})
</script>

<template>
  <div v-if="!roster" class="empty">
    <p>{{ t('还没有花名册') }}</p>
    <p class="faint">{{ t('请回到第 1 步解析花名册后再做映射。') }}</p>
  </div>

  <div v-else class="mapping">
    <header class="summary">
      <span class="chip">{{ t('共 {count} 个文件', { count: stats.total }) }}</span>
      <span class="chip chip-success">{{ t('已映射 {count}', { count: stats.mapped }) }}</span>
      <span class="chip" :class="stats.pending > 0 ? 'chip-warning' : 'chip-success'">
        {{ t('待处理 {count}', { count: stats.pending }) }}
      </span>
      <span v-if="stats.duplicates > 0" class="chip chip-warning">{{ t('重复 {count}', { count: stats.duplicates }) }}</span>
      <span v-if="stats.unmatched > 0" class="chip chip-danger">{{ t('未匹配 {count}', { count: stats.unmatched }) }}</span>
      <span v-if="stats.autoNumbered > 0" class="chip chip-accent">{{ t('自动编号 {count}', { count: stats.autoNumbered }) }}</span>
      <span v-if="stats.duplicateMappings > 0" class="chip chip-warning">
        {{ t('重复映射 {count} 组', { count: stats.duplicateMappings }) }}
      </span>
      <span class="spacer" />
      <button type="button" class="btn btn-accent btn-sm" @click="autoAssign">{{ t('重新自动匹配') }}</button>
      <button type="button" class="btn btn-ghost btn-sm" :disabled="stats.mapped === 0" @click="resetMappings">
        {{ t('清空映射') }}
      </button>
    </header>

    <div class="columns">
      <!-- 左：文件队列 -->
      <section class="panel left">
        <div class="panel-head">
          <h3>{{ t('文件队列') }}</h3>
          <div class="tabs" role="tablist">
            <button
              type="button"
              role="tab"
              class="tab"
              :class="{ active: filter === 'all' }"
              :aria-selected="filter === 'all'"
              @click="filter = 'all'"
            >
              {{ t('全部 {count}', { count: stats.total }) }}
            </button>
            <button
              type="button"
              role="tab"
              class="tab"
              :class="{ active: filter === 'pending' }"
              :aria-selected="filter === 'pending'"
              @click="filter = 'pending'"
            >
              {{ t('待处理 {count}', { count: stats.pending }) }}
            </button>
            <button
              type="button"
              role="tab"
              class="tab"
              :class="{ active: filter === 'mapped' }"
              :aria-selected="filter === 'mapped'"
              @click="filter = 'mapped'"
            >
              已映射 {{ stats.mapped }}
            </button>
          </div>
        </div>

        <ul class="file-list">
          <li
            v-for="entry in visibleQueue"
            :key="entry.fileName"
            class="file-card"
            :class="{ active: entry.fileName === selectedFile, mapped: entry.status === 'mapped' }"
          >
            <header class="card-head">
              <span class="chip" :class="statusClass(entry)">{{ statusLabel(entry) }}</span>
              <span
                v-if="entry.duplicateIndex > 0"
                class="chip chip-warning"
                :title="t('目标名重复，已自动追加编号')"
              >
                {{ t('重名·已编号') }}
              </span>
              <span
                v-if="entry.duplicateStudent"
                class="chip chip-warning"
                :title="t('同一学生被多个文件占用')"
              >
                {{ t('同一学生重复') }}
              </span>
              <span v-if="!entry.newName && entry.status === 'duplicate'" class="chip">
                {{ t('{count} 个候选人', { count: entry.candidates.length }) }}
              </span>
              <span class="spacer" />
              <span class="card-actions">
                <button
                  v-if="entry.suggestion?.status === 'matched'"
                  type="button"
                  class="btn btn-accent btn-sm"
                  @click="useSuggestion(entry.fileName)"
                >
                  {{ t('用建议') }}
                </button>
                <button
                  v-if="entry.status === 'mapped'"
                  type="button"
                  class="btn btn-ghost btn-sm"
                  @click="removeMapping(entry.fileName)"
                >
                  {{ t('取消') }}
                </button>
              </span>
            </header>

            <button type="button" class="card-body" @click="selectFile(entry.fileName)">
              <span class="name-line">
                <span class="name-tag">{{ t('原名') }}</span>
                <span class="old-name">{{ entry.fileName }}</span>
              </span>
              <span class="name-line">
                <span class="name-tag">{{ t('新名') }}</span>
                <span class="new-name" :class="{ 'unmatched-name': !entry.newName }">
                  {{ entry.newName || t('待命名') }}
                </span>
              </span>
            </button>
          </li>

          <li v-if="visibleQueue.length === 0" class="empty-row faint">
            {{ filter === 'pending' ? t('所有文件都处理完了。') : t('这个筛选下没有文件。') }}
          </li>
        </ul>
      </section>

      <!-- 右：学生列表 -->
      <section class="panel right">
        <div class="panel-head">
          <h3>{{ t('花名册') }}</h3>
          <input
            v-model="search"
            class="field search"
            type="search"
            :placeholder="t('搜索学生')"
            :aria-label="t('搜索学生')"
          />
        </div>

        <p class="selection faint">
          <template v-if="selectedEntry">
            {{ t('正在为 {name} 选择学生', { name: selectedEntry.fileName }) }}
          </template>
          <template v-else>{{ t('先在左侧点一个文件，再点右侧学生完成映射') }}</template>
        </p>

        <ul class="student-list">
          <li
            v-for="row in filteredRows"
            :key="row.rowIndex"
            class="student-row"
            :class="{ picked: selectedEntry?.rowIndex === row.rowIndex }"
          >
            <button type="button" class="student-main" :disabled="!selectedFile" @click="pickRow(row.rowIndex)">
              <span class="student-names">
                <span class="student-new" :class="{ renamed: row.newName !== '' }">
                  {{ row.newName || row.label }}
                </span>
                <span v-if="row.newName !== ''" class="student-old faint">{{ row.label }}</span>
              </span>
              <span v-if="row.takenBy.length > 0" class="chip chip-accent chip-sm">
                {{ t('已被 {count} 个文件占用', { count: row.takenBy.length }) }}
              </span>
            </button>
          </li>

          <li v-if="filteredRows.length === 0" class="empty-row faint">{{ t('没有匹配的学生') }}</li>
        </ul>

        <div class="custom">
          <input
            v-model="customName"
            class="field"
            type="text"
            :placeholder="t('自由输入新文件名（如：张三 补交）')"
            :aria-label="t('自由输入新文件名')"
            :disabled="!selectedEntry"
            @keydown.enter.prevent="applyCustomName"
          />
          <button type="button" class="btn" :disabled="!selectedEntry || customName.trim() === ''" @click="applyCustomName">
            {{ t('使用') }}
          </button>
        </div>
        <p class="faint tiny">
          {{ t('自定义名称不关联花名册行；关键词为 {keywords}。', { keywords: keywords.join(' → ') || t('（未选择）') }) }}
        </p>
      </section>
    </div>
  </div>
</template>

<style scoped>
.mapping {
  display: flex;
  flex-direction: column;
  gap: var(--space-3);
}

.summary {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: var(--space-2);
}

.spacer {
  flex: 1;
}

.columns {
  display: grid;
  grid-template-columns: minmax(0, 1.2fr) minmax(0, 0.8fr);
  gap: var(--space-3);
  align-items: start;
}

.panel {
  display: flex;
  flex-direction: column;
  gap: var(--space-2);
  padding: var(--space-3);
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface);
  min-width: 0;
}

.panel-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
  flex-wrap: wrap;
}

.panel-head h3 {
  font-size: 13.5px;
}

.tabs {
  display: inline-flex;
  gap: 2px;
  padding: 3px;
  border-radius: var(--radius-sm);
  background: var(--surface-muted);
}

.tab {
  padding: 3px 8px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: var(--text-muted);
  font-size: 12px;
  cursor: pointer;
  transition: background-color 120ms ease, color 120ms ease;
}

.tab.active {
  background: var(--surface);
  color: var(--text);
  box-shadow: var(--shadow-sm);
}

.file-list,
.student-list {
  list-style: none;
  margin: 0;
  padding: 0;
  display: flex;
  flex-direction: column;
  overflow: auto;
}

.file-list {
  gap: 8px;
  padding: 2px;
  max-height: 540px;
}

.student-list {
  gap: 4px;
  max-height: 420px;
}

/* ---------- 左侧文件卡片 ---------- */

.file-card {
  border: 1px solid var(--border);
  border-radius: var(--radius-md);
  background: var(--surface);
  transition: border-color 140ms ease, box-shadow 140ms ease, background-color 140ms ease;
}

.file-card:hover {
  border-color: var(--border-strong);
  box-shadow: var(--shadow-sm);
}

.file-card.active {
  border-color: color-mix(in srgb, var(--accent) 55%, transparent);
  background: var(--accent-softer);
  box-shadow: inset 0 0 0 1px color-mix(in srgb, var(--accent) 30%, transparent);
}

.file-card.mapped {
  border-left: 3px solid color-mix(in srgb, var(--success) 50%, transparent);
}

.card-head {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 5px;
  padding: 8px 10px 0;
}

.card-actions {
  display: flex;
  gap: 2px;
}

.card-body {
  display: flex;
  flex-direction: column;
  gap: 5px;
  width: 100%;
  padding: 8px 10px 10px;
  border: 0;
  background: none;
  text-align: left;
  cursor: pointer;
}

.name-line {
  display: flex;
  align-items: flex-start;
  gap: 6px;
  min-width: 0;
}

.name-tag {
  flex: none;
  width: 28px;
  padding-top: 1px;
  color: var(--text-faint);
  font-size: 11px;
  line-height: 1.55;
}

/* 旧名：红色删除线；新名：绿色加粗。长文件名必须完整换行显示 */
.old-name,
.new-name {
  flex: 1 1 0;
  min-width: 0;
  white-space: normal;
  overflow-wrap: anywhere;
  word-break: break-word;
}

.old-name {
  color: var(--danger);
  text-decoration: line-through;
  text-decoration-color: color-mix(in srgb, var(--danger) 65%, transparent);
  font-size: 12.5px;
  line-height: 1.5;
}

.compare-arrow {
  flex: none;
  font-size: 11px;
  line-height: 1.7;
  opacity: 0.85;
}

.new-name {
  color: var(--success);
  font-weight: 700;
  font-size: 13px;
  line-height: 1.5;
}

.new-name.unmatched-name {
  color: var(--text-faint);
  font-weight: 500;
  font-style: italic;
}

.search {
  width: 150px;
  padding: 5px 10px;
  font-size: 12.5px;
}

.selection {
  font-size: 12px;
  min-height: 18px;
}

.selection strong {
  color: var(--text);
}

.student-row {
  border-radius: var(--radius-sm);
  border: 1px solid transparent;
}

.student-row:hover {
  background: var(--surface-hover);
}

.student-row.picked {
  border-color: color-mix(in srgb, var(--accent) 45%, transparent);
  background: var(--accent-softer);
}

.student-main {
  width: 100%;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: var(--space-2);
  padding: 7px 10px;
  border: 0;
  background: none;
  text-align: left;
  font-size: 13px;
  cursor: pointer;
}

.student-main:disabled {
  cursor: not-allowed;
  opacity: 0.55;
}

.student-label {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.student-names {
  display: flex;
  flex-direction: column;
  gap: 1px;
  min-width: 0;
}

/* 选择时以「重命名后的名字」为主，原名作为辅助信息 */
.student-new {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-weight: 650;
}

.student-new.renamed {
  color: var(--success);
}

.student-old {
  font-size: 11.5px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.custom {
  display: flex;
  gap: 6px;
  padding-top: var(--space-2);
  border-top: 1px dashed var(--border);
}

.custom .field {
  font-size: 12.5px;
  padding: 6px 10px;
}

.empty-row {
  padding: var(--space-4);
  text-align: center;
  font-size: 12.5px;
}

.empty {
  padding: var(--space-6);
  border: 1px dashed var(--border-strong);
  border-radius: var(--radius-md);
  text-align: center;
}

.empty p:first-child {
  font-weight: 600;
}

.tiny {
  font-size: 11.5px;
}

@media (max-width: 760px) {
  .columns {
    grid-template-columns: minmax(0, 1fr);
  }

  .file-list,
  .student-list {
    max-height: 260px;
  }
}
</style>
