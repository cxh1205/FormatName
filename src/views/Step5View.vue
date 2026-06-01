<script setup lang="ts">
import { ref, computed } from 'vue'
import { useWorkflowStore } from '@/stores/workflow'
import { generateRenameCommands, generateRollbackCommands, OS_LIST } from '@/utils/fileParser'
import type { OSType } from '@/types'

const store = useWorkflowStore()

/* ---- OS 选择 ---- */
const cmdOS = ref<OSType>(store.osType)

/* ---- 统计 ---- */
const stats = computed(() => store.stats)

/* ---- 匹配信息 ---- */
const matchInfo = computed(() => store.fileMatchInfo)
function getMatchInfo(fi: number) { return matchInfo.value.find(m => m.fileIndex === fi) }
function matchText(fi: number): string {
  const m = getMatchInfo(fi)
  if (!m || m.rowIndex === null) return '未匹配'
  return `匹配到第 ${m.rowIndex + 1} 行`
}

/* ---- 未使用的花名册行名（供手动选择） ---- */
const unusedRowNames = computed(() => {
  if (!store.tableData) return []
  const usedRows = new Set<number>()
  for (const m of matchInfo.value) {
    if (m.rowIndex !== null) usedRows.add(m.rowIndex)
  }
  // 用第一个关键词列的值作为行名
  const kwCol = store.keywordColumns[0]
  if (!kwCol) return []
  return kwCol.values
    .map((v, i) => ({ index: i, name: v }))
    .filter(r => !usedRows.has(r.index) && r.name.trim().length > 0)
})

/* ---- 手动处理 ---- */
const expandedManual = ref<number | null>(null)
const manualInput = ref('')

function applyManualName(index: number) {
  const name = manualInput.value.trim()
  if (!name) return
  store.setManualFileName(index, name)
  expandedManual.value = null; manualInput.value = ''
}

function selectUnusedName(index: number, name: string) {
  store.setManualFileName(index, name)
  expandedManual.value = null
}

function skipEntry(index: number) {
  store.skipFile(index)
  expandedManual.value = null
}

/* ---- 命令脚本 ---- */
const renameScript = computed(() => generateRenameCommands(store.fileEntries, cmdOS.value))
const rollbackScript = computed(() => generateRollbackCommands(store.fileEntries, cmdOS.value))

const scriptCopied = ref<'rename' | 'rollback' | null>(null)
const confirmed = ref(false)

/** 复制命令 */
async function copyScript(type: 'rename' | 'rollback') {
  const text = type === 'rename' ? renameScript.value : rollbackScript.value
  try {
    await navigator.clipboard.writeText(text)
    scriptCopied.value = type
    setTimeout(() => {
      scriptCopied.value = null
    }, 2000)
  } catch {
    const textarea = document.createElement('textarea')
    textarea.value = text
    document.body.appendChild(textarea)
    textarea.select()
    document.execCommand('copy')
    document.body.removeChild(textarea)
    scriptCopied.value = type
    setTimeout(() => {
      scriptCopied.value = null
    }, 2000)
  }
}

/* ---- 显示列表 ---- */
const manualEntries = computed(() => store.fileEntries.filter(e => e.status === 'manual' || e.status === 'conflict'))
const displayEntries = computed(() => store.fileEntries)

/** 统计卡片 */
const statCards = computed(() => [
  { label: '文件总数', value: stats.value.total, color: 'text-gray-700', bg: 'bg-gray-50' },
  { label: '可重命名', value: stats.value.ready, color: 'text-green-700', bg: 'bg-green-50', border: 'border-green-200' },
  { label: '需手动处理', value: stats.value.manual, color: 'text-amber-700', bg: 'bg-amber-50', border: 'border-amber-200' },
  { label: '将被跳过', value: stats.value.skipped, color: 'text-gray-500', bg: 'bg-gray-50' },
])
</script>

<template>
  <div class="step-page">
    <!-- 页面头部 -->
    <div class="page-header">
      <div class="header-badge">步骤 05</div>
      <h1 class="page-title">完成重命名</h1>
      <p class="page-desc">
        预览重命名结果，处理冲突文件，并获取批量重命名脚本。
      </p>
    </div>

    <!-- 统计卡片 -->
    <div class="stats-grid">
      <div
        v-for="card in statCards"
        :key="card.label"
        class="stat-card"
        :class="[card.bg, card.border]"
      >
        <span class="stat-card-value" :class="card.color">{{ card.value }}</span>
        <span class="stat-card-label">{{ card.label }}</span>
      </div>
    </div>

    <!-- 需手动处理区域 -->
    <div v-if="manualEntries.length > 0" class="manual-section">
      <div class="section-header">
        <div class="section-header-left">
          <h3 class="section-title">需要手动处理</h3>
          <span class="section-badge warning">{{ manualEntries.length }} 个文件</span>
        </div>
        <p class="section-desc">
          以下文件存在命名冲突或无法自动生成新文件名，请手动指定。
        </p>
      </div>

      <div class="manual-list">
        <div
          v-for="entry in manualEntries"
          :key="entry.originalName"
          class="manual-item"
        >
          <div class="manual-item-header">
            <div class="manual-file-info">
              <span class="manual-file-name">{{ entry.originalName }}</span>
              <span class="manual-badge">
                {{ entry.status === 'conflict' ? '命名冲突' : '无法确定' }}
              </span>
            </div>
            <div class="manual-actions">
              <button
                class="btn-sm btn-outline"
                @click="expandedManual = expandedManual === store.fileEntries.indexOf(entry) ? null : store.fileEntries.indexOf(entry)"
              >
                {{ expandedManual === store.fileEntries.indexOf(entry) ? '收起' : '手动指定' }}
              </button>
              <button class="btn-sm btn-ghost" @click="skipEntry(store.fileEntries.indexOf(entry))">
                跳过
              </button>
            </div>
          </div>

          <!-- 展开的手动选择区 -->
          <div
            v-if="expandedManual === store.fileEntries.indexOf(entry)"
            class="manual-expand"
          >
            <!-- 未使用的花名册名称 -->
            <div v-if="unusedRowNames.length > 0" class="candidates-row">
              <span class="candidates-label">未使用的名称：</span>
              <button
                v-for="r in unusedRowNames"
                :key="r.index"
                class="candidate-btn"
                @click="selectUnusedName(store.fileEntries.indexOf(entry), r.name)"
              >
                {{ r.name }}
              </button>
            </div>

            <!-- 自定义输入 -->
            <div class="manual-input-row">
              <input
                v-model="manualInput"
                class="manual-name-input"
                :placeholder="`为 ${entry.name} 输入新文件名（不含后缀）`"
                @keydown.enter="applyManualName(store.fileEntries.indexOf(entry))"
              />
              <button
                class="btn-sm btn-primary-sm"
                :disabled="!manualInput.trim()"
                @click="applyManualName(store.fileEntries.indexOf(entry))"
              >
                确认
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>

    <!-- 所有文件预览表格 -->
    <div class="preview-section">
      <div class="section-header">
        <h3 class="section-title">新旧文件名对照</h3>
        <span class="section-badge neutral">{{ displayEntries.length }} 个文件</span>
      </div>

      <div class="table-wrapper">
        <table class="rename-table">
          <thead>
            <tr>
              <th class="rn-th" style="width: 36px">#</th>
              <th class="rn-th">原文件名</th>
              <th class="rn-th">新文件名</th>
              <th class="rn-th" style="width: 80px">匹配</th>
              <th class="rn-th" style="width: 80px">状态</th>
            </tr>
          </thead>
          <tbody>
            <tr
              v-for="(entry, i) in displayEntries"
              :key="entry.originalName + i"
              class="rn-row"
              :class="{
                'row-ready': entry.status === 'ready',
                'row-manual': entry.status === 'manual' || entry.status === 'conflict',
                'row-skipped': entry.status === 'skipped',
              }"
            >
              <td class="rn-td rn-num">{{ i + 1 }}</td>
              <td class="rn-td rn-old">{{ entry.originalName }}</td>
              <td class="rn-td rn-new">
                <span v-if="entry.newName" class="new-name-text">{{ entry.newName }}{{ entry.extension }}</span>
                <span v-else class="new-name-empty">—</span>
              </td>
              <td class="rn-td">
                <span class="match-tag" :class="getMatchInfo(i)?.rowIndex !== null && getMatchInfo(i)?.rowIndex !== undefined ? 'match-ok' : 'match-no'">
                  {{ matchText(i) }}
                </span>
              </td>
              <td class="rn-td">
                <span v-if="entry.status === 'ready'" class="status-tag status-ready">就绪</span>
                <span v-else-if="entry.status === 'conflict'" class="status-tag status-conflict">冲突</span>
                <span v-else-if="entry.status === 'manual'" class="status-tag status-manual">待处理</span>
                <span v-else class="status-tag status-skipped">跳过</span>
              </td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>

    <!-- 命令脚本区 -->
    <div class="script-section">
      <div class="section-header">
        <h3 class="section-title">批量重命名脚本</h3>
        <!-- OS 选择器 -->
        <div class="os-picker">
          <button
            v-for="os in OS_LIST"
            :key="os.key"
            class="os-pick"
            :class="{ on: cmdOS === os.key }"
            @click="cmdOS = os.key"
          >
            <svg v-if="os.key.startsWith('windows')" class="os-svg" viewBox="0 0 24 24" fill="currentColor"><path d="M3 12V6.5l8-1.1V12H3zm0 .7V18l8 1v-6.3H3zm9 .6V19l9 1.5v-7.2h-9zm0-1.3h9V5.5l-9-1.3v7.3z"/></svg>
            <svg v-else-if="os.key === 'macos'" class="os-svg" viewBox="0 0 24 24" fill="currentColor"><path d="M17.05 20.28c-.98.95-2.05.8-3.08.35-1.09-.46-2.09-.48-3.24 0-1.44.62-2.2.44-3.06-.35C2.79 15.25 3.51 7.59 9.05 7.31c1.35.07 2.29.74 3.08.8 1.18-.24 2.31-.93 3.57-.84 1.51.12 2.65.72 3.4 1.8-3.12 1.87-2.38 5.98.48 7.13-.57 1.5-1.31 2.99-2.54 4.09zM12.03 7.25c-.15-2.23 1.66-4.07 3.74-4.25.29 2.58-2.34 4.5-3.74 4.25z"/></svg>
            <svg v-else class="os-svg" viewBox="0 0 24 24" fill="currentColor"><path d="M12.5.3c-3.4.8-5 2.2-5.5 4.3-.2.8-.1 1.6.2 2.3-.5-.2-1-.3-1.6-.2-.5.1-1 .4-1.3.9-.5.8-.3 1.8.8 2.1.2 0 .4.1.5.1-.3.6-.4 1.3-.3 2 .2.9.8 1.6 1.6 2 .4.2 1 .5 1.6.5h.2c-.1.6-.1 1.2 0 1.8.2 1.3 1.1 2.3 2.4 2.8 1.3.5 2.7.4 3.9-.3 1.1-.7 1.8-1.9 1.8-3.3 0-1.5-.7-2.8-1.8-3.6-.2-.2-.5-.3-.8-.4.4-.6.7-1.3.7-2.1 0-1.4-.9-2.5-2.1-3-.3-.1-.6-.2-.9-.2.2-.8.3-1.7.1-2.5-.3-1.3-1.1-2.3-2.1-3zM9.2 6.5c.3-.3.7-.4 1.1-.3.4.1.8.3 1 .7.3.4.4.9.4 1.4 0 .5-.1 1-.3 1.4-.2.4-.6.8-1 1-.4.2-.9.3-1.4.2-.5 0-.9-.2-1.2-.6-.3-.4-.4-.9-.4-1.4 0-.5.1-1 .3-1.4.2-.4.6-.8 1.5-1z"/></svg>
            {{ os.key === 'windows-ps' ? 'PS' : os.key === 'windows-cmd' ? 'CMD' : os.key === 'macos' ? 'Mac' : 'Linux' }}
          </button>
        </div>
      </div>

      <!-- 确认提示 -->
      <div v-if="!confirmed" class="confirm-card">
        <div class="confirm-icon">!</div>
        <div class="confirm-text">
          <strong>执行前请确认</strong>
          <p>请在执行重命名前备份重要文件。重命名操作不可撤销，但可以通过回滚脚本恢复。</p>
        </div>
        <button class="btn-confirm" @click="confirmed = true">
          我已知晓，查看脚本
        </button>
      </div>

      <template v-if="confirmed">
        <!-- 重命名脚本 -->
        <div class="script-card">
          <div class="script-card-header">
            <span class="script-label">重命名脚本</span>
            <button class="copy-btn-script" :class="{ copied: scriptCopied === 'rename' }" @click="copyScript('rename')">
              {{ scriptCopied === 'rename' ? '已复制' : '复制脚本' }}
            </button>
          </div>
          <pre class="script-code"><code>{{ renameScript }}</code></pre>
        </div>

        <!-- 回滚脚本 -->
        <div class="script-card">
          <div class="script-card-header">
            <span class="script-label">回滚脚本</span>
            <button class="copy-btn-script" :class="{ copied: scriptCopied === 'rollback' }" @click="copyScript('rollback')">
              {{ scriptCopied === 'rollback' ? '已复制' : '复制脚本' }}
            </button>
          </div>
          <pre class="script-code"><code>{{ rollbackScript }}</code></pre>
        </div>

        <!-- 操作提示 -->
        <div class="usage-tip">
          <h4>使用说明</h4>
          <ol>
            <li v-if="cmdOS.startsWith('windows')">
              打开 <strong>PowerShell</strong>，进入目标文件夹
            </li>
            <li v-else>
              打开终端，<code>cd</code> 进入目标文件夹
            </li>
            <li>粘贴重命名脚本并按回车执行</li>
            <li>确认文件已正确重命名</li>
            <li>如有问题，使用回滚脚本恢复原名</li>
          </ol>
        </div>
      </template>
    </div>
  </div>
</template>

<style scoped>
.step-page { max-width: 1200px; }

.page-header { margin-bottom: 28px; }
.header-badge {
  display: inline-block; font-size: 11px; font-weight: 600;
  color: #602f88; background: #f5f0fa;
  padding: 4px 10px; border-radius: 5px;
  letter-spacing: 0.6px; margin-bottom: 12px;
}
.page-title { font-size: 26px; font-weight: 700; color: #1a1d26; margin: 0 0 8px; letter-spacing: -0.5px; }
.page-desc { font-size: 14px; color: #5f6575; margin: 0; }

/* ==================== 统计卡片 ==================== */
.stats-grid {
  display: grid;
  grid-template-columns: repeat(4, 1fr);
  gap: 16px;
  margin-bottom: 28px;
}

.stat-card {
  padding: 20px;
  border-radius: 12px;
  border: 1px solid #eef0f4;
  display: flex;
  flex-direction: column;
  gap: 4px;
  background: #fff;
}

.stat-card-value { font-size: 30px; font-weight: 750; letter-spacing: -1px; }
.stat-card-label { font-size: 13px; color: #949aab; font-weight: 500; }

@media (max-width: 800px) {
  .stats-grid { grid-template-columns: repeat(2, 1fr); }
}

/* ==================== 通用标题 ==================== */
.section-header {
  display: flex;
  align-items: center;
  gap: 12px;
  margin-bottom: 16px;
  flex-wrap: wrap;
}

.section-header-left {
  display: flex;
  align-items: center;
  gap: 10px;
}

.section-title {
  font-size: 16px;
  font-weight: 650;
  color: #1a1d26;
  margin: 0;
}

.section-desc {
  font-size: 13px;
  color: #5f6575;
  margin: 0 0 0;
  width: 100%;
}

.section-badge {
  font-size: 11.5px;
  font-weight: 550;
  padding: 3px 10px;
  border-radius: 5px;
}

.section-badge.warning { background: #fffbeb; color: #d97706; border: 1px solid #fde68a; }
.section-badge.neutral { background: #f1f3f7; color: #5f6575; border: 1px solid #e5e7ed; }

/* ==================== 手动处理区 ==================== */
.manual-section {
  background: #fff;
  border: 1px solid #fde68a;
  border-radius: 12px;
  padding: 20px 24px;
  margin-bottom: 24px;
  box-shadow: 0 1px 3px rgba(0,0,0,0.03);
}

.manual-list {
  display: flex;
  flex-direction: column;
  gap: 8px;
  margin-top: 14px;
}

.manual-item {
  border: 1px solid #eef0f4;
  border-radius: 10px;
  overflow: hidden;
}

.manual-item-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 12px 16px;
  background: #fafbfc;
}

.manual-file-info {
  display: flex;
  align-items: center;
  gap: 10px;
}

.manual-file-name {
  font-size: 13.5px;
  font-family: monospace;
  color: #1a1d26;
  font-weight: 500;
}

.manual-badge {
  font-size: 11px;
  font-weight: 550;
  padding: 2px 8px;
  border-radius: 4px;
  background: #fffbeb;
  color: #d97706;
}

.manual-actions {
  display: flex;
  gap: 8px;
}

.manual-expand {
  padding: 16px;
  border-top: 1px solid #f2f3f7;
  display: flex;
  flex-direction: column;
  gap: 12px;
}

.candidates-row {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-wrap: wrap;
}

.candidates-label {
  font-size: 12px;
  color: #5f6575;
  font-weight: 500;
}

.candidate-btn {
  font-size: 12px;
  padding: 5px 12px;
  border: 1px solid #e5e7ed;
  border-radius: 5px;
  background: #fff;
  color: #384252;
  cursor: pointer;
  font-family: monospace;
  transition: all 0.1s ease;
}

.candidate-btn:hover {
  border-color: #602f88;
  color: #602f88;
  background: #faf8fd;
}

.manual-input-row {
  display: flex;
  gap: 8px;
}

.manual-name-input {
  flex: 1;
  padding: 8px 12px;
  border: 1.5px solid #e5e7ed;
  border-radius: 7px;
  font-size: 13px;
  color: #1a1d26;
  outline: none;
  font-family: monospace;
}

.manual-name-input:focus {
  border-color: #602f88;
  box-shadow: 0 0 0 2px rgba(96,47,136,0.06);
}

/* ==================== 小按钮 ==================== */
.btn-sm {
  font-size: 12px;
  padding: 5px 14px;
  border-radius: 6px;
  cursor: pointer;
  font-weight: 500;
  transition: all 0.12s ease;
}

.btn-outline {
  background: #fff;
  border: 1px solid #d0d5dd;
  color: #384252;
}

.btn-outline:hover { border-color: #602f88; color: #602f88; }

.btn-ghost {
  background: none;
  border: 1px solid transparent;
  color: #949aab;
}

.btn-ghost:hover { color: #dc2626; border-color: #fecaca; }

.btn-primary-sm {
  background: #602f88;
  border: none;
  color: #fff;
  font-weight: 550;
}

.btn-primary-sm:hover:not(:disabled) { background: #7b3fb0; }
.btn-primary-sm:disabled { background: #d0d5dd; cursor: not-allowed; }

/* ==================== 文件预览表格 ==================== */
.preview-section {
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
  padding: 20px 24px;
  margin-bottom: 24px;
  box-shadow: 0 1px 3px rgba(0,0,0,0.03);
}

.table-wrapper {
  overflow-x: auto;
  max-height: 400px;
  overflow-y: auto;
}

.rename-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 13px;
}

.rn-th {
  text-align: left;
  padding: 10px 14px;
  font-size: 11.5px;
  font-weight: 600;
  color: #949aab;
  text-transform: uppercase;
  letter-spacing: 0.3px;
  border-bottom: 2px solid #e5e7ed;
  position: sticky;
  top: 0;
  background: #fff;
}

.rn-row {
  border-bottom: 1px solid #f8f9fb;
  transition: background 0.1s ease;
}

.rn-row:hover { background: #fafbfc; }
.rn-row.row-skipped { opacity: 0.5; }

.rn-td { padding: 10px 14px; }

.rn-num {
  font-size: 11.5px;
  color: #b0b7c3;
  font-weight: 500;
}

.rn-old {
  font-family: monospace;
  font-size: 12.5px;
  color: #5f6575;
}

.rn-new {
  font-family: monospace;
  font-size: 12.5px;
}

.new-name-text {
  color: #602f88;
  font-weight: 550;
  padding: 3px 8px;
  background: #faf8fd;
  border-radius: 4px;
}

.new-name-empty { color: #b0b7c3; }

.status-tag {
  font-size: 11px;
  font-weight: 550;
  padding: 3px 8px;
  border-radius: 4px;
}

.status-ready { background: #f0fdf4; color: #16a34a; }
.status-conflict { background: #fef2f2; color: #dc2626; }
.status-manual { background: #fffbeb; color: #d97706; }
.status-skipped { background: #f1f3f7; color: #949aab; }

.match-tag { font-size: 11px; font-weight: 500; padding: 2px 8px; border-radius: 4px; }
.match-ok  { background: #ecfdf5; color: #16a34a; }
.match-no  { background: #fffbeb; color: #d97706; }

/* ==================== OS 选择器 ==================== */
.os-picker { display: flex; gap: 2px; background: #f1f3f7; border-radius: 8px; padding: 3px; }
.os-pick {
  display: flex; align-items: center; gap: 5px;
  padding: 6px 12px; border: none; background: transparent;
  border-radius: 6px; cursor: pointer;
  font-size: 12px; font-weight: 500; color: #6b7280;
  transition: all 0.15s ease;
}
.os-pick:hover { color: #1e2129; }
.os-pick.on { background: #fff; color: #1e2129; font-weight: 600; box-shadow: 0 1px 2px rgba(0,0,0,0.05); }
.os-svg { width: 14px; height: 14px; }

/* ==================== 脚本区 ==================== */
.script-section {
  margin-bottom: 24px;
}

.confirm-card {
  display: flex;
  align-items: flex-start;
  gap: 16px;
  padding: 20px 24px;
  background: #fffbeb;
  border: 1px solid #fde68a;
  border-radius: 12px;
}

.confirm-icon {
  width: 32px; height: 32px;
  border-radius: 50%;
  background: #f59e0b;
  color: #fff;
  font-size: 18px;
  font-weight: 700;
  display: flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
}

.confirm-text strong { font-size: 14px; color: #1a1d26; }
.confirm-text p { font-size: 13px; color: #5f6575; margin: 4px 0 0; line-height: 1.5; }

.btn-confirm {
  margin-left: auto;
  padding: 10px 20px;
  font-size: 13px;
  font-weight: 600;
  color: #fff;
  background: #602f88;
  border: none;
  border-radius: 8px;
  cursor: pointer;
  flex-shrink: 0;
  transition: all 0.15s ease;
}

.btn-confirm:hover { background: #7b3fb0; }

.script-card {
  background: #1a1d26;
  border-radius: 10px;
  overflow: hidden;
  margin-bottom: 16px;
}

.script-card-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 16px;
  background: rgba(255,255,255,0.04);
  border-bottom: 1px solid rgba(255,255,255,0.06);
}

.script-label {
  font-size: 12px;
  color: #949aab;
  font-weight: 500;
}

.copy-btn-script {
  font-size: 11.5px;
  font-weight: 550;
  padding: 4px 12px;
  border: 1px solid rgba(255,255,255,0.15);
  border-radius: 5px;
  background: rgba(255,255,255,0.06);
  color: #d0d5dd;
  cursor: pointer;
  transition: all 0.15s ease;
}

.copy-btn-script:hover { background: rgba(255,255,255,0.12); color: #fff; }
.copy-btn-script.copied {
  background: rgba(22,163,74,0.15);
  border-color: rgba(22,163,74,0.3);
  color: #4ade80;
}

.script-code {
  margin: 0;
  padding: 16px;
  font-family: 'JetBrains Mono', 'Fira Code', monospace;
  font-size: 13px;
  line-height: 1.7;
  color: #e2e8f0;
  overflow-x: auto;
  white-space: pre-wrap;
}

/* ==================== 使用说明 ==================== */
.usage-tip {
  background: #f0fdf4;
  border: 1px solid #bbf7d0;
  border-radius: 10px;
  padding: 18px 22px;
}

.usage-tip h4 {
  font-size: 13.5px;
  font-weight: 650;
  color: #16a34a;
  margin: 0 0 10px;
}

.usage-tip ol {
  margin: 0;
  padding-left: 20px;
  font-size: 13px;
  color: #384252;
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.usage-tip code {
  padding: 2px 6px;
  background: rgba(0,0,0,0.06);
  border-radius: 3px;
  font-size: 12.5px;
}
</style>
