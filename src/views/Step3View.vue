<script setup lang="ts">
import { ref, computed } from 'vue'
import { useRouter } from 'vue-router'
import { useWorkflowStore } from '@/stores/workflow'
import { sortByPriority } from '@/utils/keywordAnalyzer'
import type { KeywordAnalysis } from '@/utils/keywordAnalyzer'

const router = useRouter()
const store = useWorkflowStore()

const selectedIds = ref<string[]>([...store.selectedKeywordIds])
const columns = computed(() => store.tableData?.columns ?? [])
const analyses = computed(() => store.columnAnalyses)

/** 按优先级排序的分析结果 */
const sortedAnalyses = computed(() => {
  const list = [...analyses.value]
  return sortByPriority(list)
})

const hasSelection = computed(() => selectedIds.value.length > 0)
const selectedCount = computed(() => selectedIds.value.length)

function toggleColumn(colId: string) {
  const idx = selectedIds.value.indexOf(colId)
  if (idx >= 0) { selectedIds.value.splice(idx, 1) }
  else { selectedIds.value.push(colId) }
}

function selectAllRecommended() {
  const recommended = analyses.value
    .filter((a) => a.recommendation === 'recommended')
    .map((a) => a.columnId)
  selectedIds.value = [...new Set([...selectedIds.value, ...recommended])]
}

function clearAll() { selectedIds.value = [] }

/** 优先级标签 */
function priorityLabel(a: KeywordAnalysis): string {
  if (a.priority <= 2) return '首选'
  if (a.priority <= 4) return '可用'
  if (a.priority <= 5) return '备选'
  return '不建议'
}

function priorityClass(a: KeywordAnalysis): string {
  if (a.priority <= 2) return 'pri-high'
  if (a.priority <= 5) return 'pri-mid'
  return 'pri-low'
}

function goNext() {
  if (!hasSelection.value) return
  store.setSelectedKeywords(selectedIds.value)
  store.navigateToStep(4)
  router.push('/step4')
}
</script>

<template>
  <div class="step-page">
    <!-- 页面头部 -->
    <div class="page-header">
      <div class="header-badge">步骤 03</div>
      <h1 class="page-title">选取关键词</h1>
      <p class="page-desc">
        勾选要用于构建文件名的列作为关键词。系统会智能分析每列数据质量，为你推荐最佳选择。
      </p>
    </div>

    <!-- 规则说明卡 -->
    <div class="rules-card">
      <div class="rules-title">智能推荐规则</div>
      <div class="rules-grid">
        <div class="rule-item rule-positive">
          <span class="rule-dot"></span>
          <span>内容无重复项优先推荐</span>
        </div>
        <div class="rule-item rule-positive">
          <span class="rule-dot"></span>
          <span>平均字数 ≥ 2 优先推荐</span>
        </div>
        <div class="rule-item rule-negative">
          <span class="rule-dot"></span>
          <span>存在重复项不推荐</span>
        </div>
        <div class="rule-item rule-negative">
          <span class="rule-dot"></span>
          <span>平均字数 &lt; 2 不推荐</span>
        </div>
        <div class="rule-item rule-negative">
          <span class="rule-dot"></span>
          <span>全数字不适合做关键词</span>
        </div>
        <div class="rule-item rule-negative">
          <span class="rule-dot"></span>
          <span>空值率过高不推荐</span>
        </div>
      </div>
    </div>

    <!-- 列选择 -->
    <div class="columns-card">
      <div class="columns-card-header">
        <h3 class="columns-card-title">
          选择关键词列
          <span class="selection-count">已选 {{ selectedCount }} / {{ columns.length }} 列</span>
        </h3>
        <div class="selection-actions">
          <button class="action-link" @click="selectAllRecommended">全选推荐项</button>
          <button class="action-link" @click="clearAll">清空</button>
        </div>
      </div>

      <div class="columns-list">
        <div
          v-for="sa in sortedAnalyses"
          :key="sa.columnId"
          class="column-item"
          :class="{
            selected: selectedIds.includes(sa.columnId),
          }"
          @click="toggleColumn(sa.columnId)"
        >
          <div class="column-checkbox" :class="{ checked: selectedIds.includes(sa.columnId) }">
            <span v-if="selectedIds.includes(sa.columnId)" class="check-icon">✓</span>
          </div>

          <div class="column-info">
            <div class="column-name-row">
              <!-- 优先级排名 -->
              <span class="pri-num" :class="priorityClass(sa)">P{{ sa.priority }}</span>
              <span class="column-name">{{ columns.find(c => c.id === sa.columnId)?.name }}</span>
              <span class="pri-tag" :class="priorityClass(sa)">{{ priorityLabel(sa) }}</span>
            </div>

            <div class="column-meta">
              <span>{{ columns.find(c => c.id === sa.columnId)?.values.length ?? 0 }} 条</span>
              <span class="meta-sep">·</span>
              <span>{{ sa.hasDuplicates ? '有重复' : '无重复' }}</span>
              <span class="meta-sep">·</span>
              <span>{{ sa.isNumeric ? '纯数字' : '文字' }}</span>
              <span v-if="sa.reason" class="meta-sep">·</span>
              <span v-if="sa.reason" class="meta-reason">{{ sa.reason }}</span>
            </div>

            <div class="column-preview">
              <span
                v-for="(v, i) in (columns.find(c => c.id === sa.columnId)?.values ?? []).slice(0, 5)"
                :key="i"
                class="preview-tag"
              >{{ v || '(空)' }}</span>
            </div>
          </div>
        </div>
      </div>

      <!-- 操作栏 -->
      <div class="step-action-bar">
        <button
          class="btn-primary"
          :disabled="!hasSelection"
          @click="goNext"
        >
          下一步 · 构建文件名
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.step-page { max-width: 1200px; }

.page-header { margin-bottom: 24px; }
.header-badge {
  display: inline-block;
  font-size: 11px; font-weight: 600;
  color: #602f88; background: #f5f0fa;
  padding: 4px 10px; border-radius: 5px;
  letter-spacing: 0.6px; margin-bottom: 12px;
}
.page-title { font-size: 26px; font-weight: 700; color: #1a1d26; margin: 0 0 8px; letter-spacing: -0.5px; }
.page-desc { font-size: 14px; color: #5f6575; margin: 0; line-height: 1.6; }

/* ==================== 规则说明卡 ==================== */
.rules-card {
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
  padding: 18px 22px;
  margin-bottom: 20px;
  box-shadow: 0 1px 3px rgba(0,0,0,0.03);
}

.rules-title {
  font-size: 12.5px;
  font-weight: 650;
  color: #1a1d26;
  margin-bottom: 12px;
}

.rules-grid {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 8px 20px;
}

.rule-item {
  display: flex;
  align-items: center;
  gap: 8px;
  font-size: 12.5px;
  color: #5f6575;
}

.rule-dot {
  width: 6px; height: 6px;
  border-radius: 50%;
  flex-shrink: 0;
}

.rule-positive .rule-dot { background: #16a34a; }
.rule-negative .rule-dot { background: #d97706; }

/* ==================== 列选择卡 ==================== */
.columns-card {
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
  overflow: hidden;
  box-shadow: 0 1px 3px rgba(0,0,0,0.03);
}

.columns-card-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 16px 22px;
  border-bottom: 1px solid #f2f3f7;
}

.columns-card-title {
  font-size: 15px;
  font-weight: 650;
  color: #1a1d26;
  margin: 0;
}

.selection-count {
  font-size: 12px;
  color: #949aab;
  font-weight: 450;
  margin-left: 10px;
}

.selection-actions {
  display: flex;
  gap: 12px;
}

.action-link {
  font-size: 12.5px;
  color: #602f88;
  background: none;
  border: none;
  cursor: pointer;
  font-weight: 500;
  padding: 0;
}

.action-link:hover { text-decoration: underline; }

/* ==================== 列列表 ==================== */
.columns-list {
  display: flex;
  flex-direction: column;
}

.column-item {
  display: flex;
  gap: 14px;
  padding: 16px 22px;
  border-bottom: 1px solid #f8f9fb;
  cursor: pointer;
  transition: all 0.12s ease;
}

.column-item:hover { background: #fafbfc; }
.column-item.selected { background: #faf8fd; }
.column-item:last-child { border-bottom: none; }

/* ==================== 勾选框 ==================== */
.column-checkbox {
  width: 22px; height: 22px;
  border: 2px solid #d0d5dd;
  border-radius: 6px;
  display: flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
  margin-top: 2px;
  transition: all 0.12s ease;
}

.column-checkbox.checked {
  background: #602f88;
  border-color: #602f88;
}

.check-icon {
  font-size: 12px;
  color: #fff;
  font-weight: 700;
}

.column-item.recommended:not(.selected) .column-checkbox {
  border-color: #b68fd6;
  box-shadow: 0 0 0 3px rgba(96,47,136,0.06);
}

/* ==================== 列信息 ==================== */
.column-info {
  flex: 1;
  min-width: 0;
}

.column-name-row {
  display: flex;
  align-items: center;
  gap: 10px;
  margin-bottom: 6px;
}

.column-name {
  font-size: 14px;
  font-weight: 600;
  color: #1a1d26;
}

.pri-num {
  font-size: 10px; font-weight: 700;
  width: 22px; height: 22px; border-radius: 50%;
  display: flex; align-items: center; justify-content: center;
  flex-shrink: 0;
}
.pri-high { background: #ecfdf5; color: #16a34a; }
.pri-mid  { background: #fefce8; color: #ca8a04; }
.pri-low  { background: #fef2f2; color: #dc2626; }

.pri-tag {
  font-size: 10.5px; font-weight: 550;
  padding: 3px 8px; border-radius: 5px;
}
.pri-tag.pri-high { background: #f0fdf4; color: #16a34a; border: 1px solid #bbf7d0; }
.pri-tag.pri-mid  { background: #fffbeb; color: #d97706; border: 1px solid #fde68a; }
.pri-tag.pri-low  { background: #fef2f2; color: #dc2626; border: 1px solid #fecaca; }

.column-meta {
  display: flex;
  align-items: center;
  gap: 6px;
  font-size: 12px;
  color: #949aab;
  margin-bottom: 8px;
  flex-wrap: wrap;
}

.meta-sep { color: #d0d5dd; }
.meta-reason { color: #d97706; font-weight: 500; }

.column-preview {
  display: flex;
  gap: 4px;
  flex-wrap: wrap;
}

.preview-tag {
  font-size: 11.5px;
  padding: 3px 8px;
  background: #f1f3f7;
  border-radius: 4px;
  color: #5f6575;
  font-family: 'JetBrains Mono', monospace;
}

/* ==================== 操作栏 ==================== */
.step-action-bar {
  display: flex;
  justify-content: flex-end;
  padding: 16px 22px;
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

@media (max-width: 800px) {
  .rules-grid { grid-template-columns: repeat(2, 1fr); }
}
</style>
