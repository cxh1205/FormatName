<script setup lang="ts">
import { ref, computed } from 'vue'
import { useRouter } from 'vue-router'
import { useWorkflowStore } from '@/stores/workflow'
import { OS_LIST, detectOS } from '@/utils/fileParser'
import type { OSType } from '@/types'

const router = useRouter()
const store = useWorkflowStore()

const activeTab = ref<OSType>(store.osType)
const inputText = ref('')
const copyState = ref<'idle' | 'copied'>('idle')

const defaultOS = detectOS()
const currentOS = computed(() => OS_LIST.find(o => o.key === activeTab.value) ?? OS_LIST[0]!)

const hasInput = computed(() => inputText.value.trim().length > 0)
const hasExistingData = computed(() => store.fileEntries.length > 0)

if (hasExistingData.value) {
  inputText.value = store.fileEntries.map(e => e.originalName).join('\n')
}

function switchTab(key: OSType) {
  activeTab.value = key
  store.setOSType(key)
}

async function copyCommand() {
  try {
    await navigator.clipboard.writeText(currentOS.value.listCmd)
    copyState.value = 'copied'
    setTimeout(() => { copyState.value = 'idle' }, 2000)
  } catch {
    const ta = document.createElement('textarea')
    ta.value = currentOS.value.listCmd
    document.body.appendChild(ta); ta.select()
    document.execCommand('copy'); document.body.removeChild(ta)
    copyState.value = 'copied'
    setTimeout(() => { copyState.value = 'idle' }, 2000)
  }
}

/** 是否有表格数据（路径B可用） */
const hasTableRoute = computed(() => store.hasTableData && store.hasKeywords && store.hasNamingRules)

/** 已完成步骤1且路径B也完成 → 可直通步骤5 */
const canGoDirectly = computed(() => store.pathAComplete && store.pathBComplete)

/** 点击确认（统一入口） */
function confirmStep1() {
  if (!hasInput.value) return
  store.setFileNames(inputText.value)
}

/** 点击：路径A 直接重命名 */
function goPathA() {
  confirmStep1()
  store.completeStep1PathA()
  store.navigateToStep(5)
  router.push('/step5')
}

/** 点击：路径B 导入表格辅助 */
function goPathB() {
  confirmStep1()
  store.navigateToStep(2)
  router.push('/step2')
}

/** 关闭跳转弹窗——选择去步骤2 */
function dialogGoStep2() {
  store.dismissJumpDialog()
  confirmStep1()
  store.navigateToStep(2)
  router.push('/step2')
}

/** 关闭跳转弹窗——选择去步骤5 */
function dialogGoStep5() {
  store.dismissJumpDialog()
  goPathA()
}

/** 解析结果预览（显示全部文件） */
const previewEntries = computed(() => {
  if (!inputText.value.trim()) return []
  const lines = inputText.value.trim().split('\n').filter((l) => l.trim())
  return lines.map((line) => {
    const dotIndex = line.lastIndexOf('.')
    if (dotIndex <= 0) return { original: line, name: line, ext: '' }
    return {
      original: line,
      name: line.substring(0, dotIndex),
      ext: line.substring(dotIndex),
    }
  })
})
</script>

<template>
  <div class="step-page">
    <!-- 页面头部 -->
    <div class="page-header">
      <div class="header-badge">步骤 01</div>
      <h1 class="page-title">获取文件名</h1>
      <p class="page-desc">
        使用命令行工具提取目标文件夹中所有文件的名称，粘贴到右侧输入框中。
      </p>
    </div>

    <div class="step-body two-col">
      <!-- 左侧：Tabs + 操作说明 -->
      <div class="col-left">
        <!-- Tab 切换 -->
        <div class="os-tabs">
          <button
            v-for="os in OS_LIST"
            :key="os.key"
            class="os-tab"
            :class="{ active: activeTab === os.key, recommended: os.key === defaultOS }"
            @click="switchTab(os.key)"
          >
            <!-- Win11 图标 -->
            <svg v-if="os.key === 'windows-ps' || os.key === 'windows-cmd'" class="tab-icon" viewBox="0 0 24 24" fill="currentColor"><path d="M3 12V6.5l8-1.1V12H3zm0 .7V18l8 1v-6.3H3zm9 .6V19l9 1.5v-7.2h-9zm0-1.3h9V5.5l-9-1.3v7.3z"/></svg>
            <!-- Apple 图标 -->
            <svg v-else-if="os.key === 'macos'" class="tab-icon" viewBox="0 0 24 24" fill="currentColor"><path d="M17.05 20.28c-.98.95-2.05.8-3.08.35-1.09-.46-2.09-.48-3.24 0-1.44.62-2.2.44-3.06-.35C2.79 15.25 3.51 7.59 9.05 7.31c1.35.07 2.29.74 3.08.8 1.18-.24 2.31-.93 3.57-.84 1.51.12 2.65.72 3.4 1.8-3.12 1.87-2.38 5.98.48 7.13-.57 1.5-1.31 2.99-2.54 4.09zM12.03 7.25c-.15-2.23 1.66-4.07 3.74-4.25.29 2.58-2.34 4.5-3.74 4.25z"/></svg>
            <!-- Linux 图标 -->
            <svg v-else class="tab-icon" viewBox="0 0 24 24" fill="currentColor"><path d="M12.5.3c-3.4.8-5 2.2-5.5 4.3-.2.8-.1 1.6.2 2.3-.5-.2-1-.3-1.6-.2-.5.1-1 .4-1.3.9-.5.8-.3 1.8.8 2.1.2 0 .4.1.5.1-.3.6-.4 1.3-.3 2 .2.9.8 1.6 1.6 2 .4.2 1 .5 1.6.5h.2c-.1.6-.1 1.2 0 1.8.2 1.3 1.1 2.3 2.4 2.8 1.3.5 2.7.4 3.9-.3 1.1-.7 1.8-1.9 1.8-3.3 0-1.5-.7-2.8-1.8-3.6-.2-.2-.5-.3-.8-.4.4-.6.7-1.3.7-2.1 0-1.4-.9-2.5-2.1-3-.3-.1-.6-.2-.9-.2.2-.8.3-1.7.1-2.5-.3-1.3-1.1-2.3-2.1-3zM9.2 6.5c.3-.3.7-.4 1.1-.3.4.1.8.3 1 .7.3.4.4.9.4 1.4 0 .5-.1 1-.3 1.4-.2.4-.6.8-1 1-.4.2-.9.3-1.4.2-.5 0-.9-.2-1.2-.6-.3-.4-.4-.9-.4-1.4 0-.5.1-1 .3-1.4.2-.4.6-.8 1.5-1z"/></svg>
            <span class="tab-label">{{ os.label }}</span>
          </button>
        </div>

        <!-- 操作步骤 -->
        <div class="instruction-card">
          <h3 class="instruction-title">{{ currentOS.label }} 操作步骤</h3>
          <ol class="step-list-num">
            <li v-for="(step, i) in currentOS.steps" :key="i">
              <span class="step-marker">{{ i + 1 }}</span>
              <span>{{ step }}</span>
            </li>
          </ol>

          <div class="command-box">
            <div class="command-header">
              <span class="command-label">执行命令</span>
              <button class="copy-btn" :class="copyState" @click="copyCommand">
                <span v-if="copyState === 'copied'">已复制</span>
                <span v-else>复制命令</span>
              </button>
            </div>
            <pre class="command-code"><code>{{ currentOS.listCmd }}</code></pre>
          </div>
        </div>
      </div>

      <!-- 右侧：输入区域 -->
      <div class="col-right">
        <div class="input-card">
          <div class="input-card-header">
            <h3 class="card-title">粘贴文件名列表</h3>
            <span class="input-hint">每行一个文件名，支持任意数量</span>
          </div>

          <textarea
            v-model="inputText"
            class="file-input"
            placeholder="将命令输出的文件名列表粘贴到这里...&#10;&#10;例如：&#10;IMG_001.jpg&#10;IMG_002.jpg&#10;IMG_003.jpg"
            rows="14"
          ></textarea>

          <!-- 预览 -->
          <div v-if="previewEntries.length > 0" class="preview-section">
            <div class="preview-header">
              <span>解析预览</span>
              <span class="preview-count">共 {{ inputText.trim().split('\n').filter(l => l.trim()).length }} 个文件</span>
            </div>
            <div class="preview-table">
              <div class="preview-row preview-row-header">
                <span class="preview-col">原始文件名</span>
                <span class="preview-col">文件名</span>
                <span class="preview-col">后缀</span>
              </div>
              <div v-for="(entry, i) in previewEntries" :key="i" class="preview-row">
                <span class="preview-col orig">{{ entry.original }}</span>
                <span class="preview-col name">{{ entry.name }}</span>
                <span class="preview-col ext">{{ entry.ext || '（无）' }}</span>
              </div>
            </div>
          </div>

          <!-- 操作按钮 -->
          <div class="action-bar">
            <div v-if="hasExistingData" class="existing-hint">
              已加载 {{ store.fileEntries.length }} 个文件
            </div>
            <div class="action-buttons">
              <!-- 路径B未完成 → 强制引导步骤2 -->
              <template v-if="!store.pathBComplete">
                <button
                  class="btn-primary"
                  :disabled="!hasInput"
                  @click="goPathB"
                >
                  下一步 · 导入表格
                  <span class="btn-sub">通过表格数据构建新文件名</span>
                </button>
              </template>
              <template v-else>
                <button
                  class="btn-secondary-lg"
                  :disabled="!hasInput"
                  @click="goPathB"
                >
                  重新导入表格
                  <span class="btn-sub">返回修改表格数据</span>
                </button>
                <button
                  class="btn-primary"
                  :disabled="!hasInput"
                  @click="goPathA"
                >
                  进入完成重命名
                  <span class="btn-sub">全部就绪，开始重命名</span>
                </button>
              </template>
            </div>
          </div>
        </div>
      </div>
    </div>
  </div>
</template>

<style scoped>
/* ==================== 页面布局 ==================== */
.step-page {
  max-width: 1200px;
}

.page-header {
  margin-bottom: 28px;
}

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

.page-title {
  font-size: 26px;
  font-weight: 700;
  color: #1a1d26;
  letter-spacing: -0.5px;
  margin: 0 0 8px;
}

.page-desc {
  font-size: 14px;
  color: #5f6575;
  margin: 0;
  line-height: 1.6;
}

/* ==================== 双栏布局 ==================== */
.two-col {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 24px;
  align-items: start;
}

@media (max-width: 1000px) {
  .two-col {
    grid-template-columns: 1fr;
  }
}

/* ==================== OS Tabs ==================== */
.os-tabs {
  display: flex;
  gap: 4px;
  background: #f1f3f7;
  border-radius: 10px;
  padding: 4px;
  margin-bottom: 20px;
}

.os-tab {
  flex: 1;
  display: flex;
  align-items: center;
  gap: 7px;
  padding: 10px 12px;
  border: none;
  background: transparent;
  border-radius: 7px;
  cursor: pointer;
  font-size: 13px;
  color: #5f6575;
  font-weight: 500;
  transition: all 0.15s ease;
  white-space: nowrap;
}

.os-tab:hover {
  color: #1a1d26;
}

.os-tab.active {
  background: #fff;
  color: #1a1d26;
  font-weight: 600;
  box-shadow: 0 1px 3px rgba(0, 0, 0, 0.06), 0 1px 2px rgba(0, 0, 0, 0.04);
}

.tab-icon {
  font-size: 16px;
}

.os-tab.recommended::after {
  content: '推荐';
  font-size: 9px; font-weight: 600;
  color: #16a34a;
  background: #f0fdf4;
  padding: 1px 5px;
  border-radius: 3px;
  position: absolute; top: -6px; right: -6px;
}

/* ==================== 操作步骤卡片 ==================== */
.instruction-card {
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
  padding: 22px 24px;
  box-shadow: 0 1px 3px rgba(0, 0, 0, 0.03);
}

.instruction-title {
  font-size: 14px;
  font-weight: 650;
  color: #1a1d26;
  margin: 0 0 18px;
}

.step-list-num {
  list-style: none;
  padding: 0;
  margin: 0 0 20px;
  display: flex;
  flex-direction: column;
  gap: 14px;
}

.step-list-num li {
  display: flex;
  align-items: flex-start;
  gap: 12px;
  font-size: 13.5px;
  color: #384252;
  line-height: 1.5;
}

.step-marker {
  width: 22px;
  height: 22px;
  border-radius: 50%;
  background: #f5f0fa;
  color: #602f88;
  font-size: 11px;
  font-weight: 700;
  display: flex;
  align-items: center;
  justify-content: center;
  flex-shrink: 0;
}

/* ==================== 命令展示框 ==================== */
.command-box {
  background: #1a1d26;
  border-radius: 10px;
  overflow: hidden;
}

.command-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 16px;
  background: rgba(255, 255, 255, 0.04);
  border-bottom: 1px solid rgba(255, 255, 255, 0.06);
}

.command-label {
  font-size: 12px;
  color: #949aab;
  font-weight: 500;
}

.copy-btn {
  font-size: 11.5px;
  font-weight: 550;
  padding: 4px 12px;
  border: 1px solid rgba(255, 255, 255, 0.15);
  border-radius: 5px;
  background: rgba(255, 255, 255, 0.06);
  color: #d0d5dd;
  cursor: pointer;
  transition: all 0.15s ease;
}

.copy-btn:hover {
  background: rgba(255, 255, 255, 0.12);
  color: #fff;
}

.copy-btn.copied {
  background: rgba(22, 163, 74, 0.15);
  border-color: rgba(22, 163, 74, 0.3);
  color: #4ade80;
}

.command-code {
  margin: 0;
  padding: 14px 16px;
  font-family: 'JetBrains Mono', 'Fira Code', 'Cascadia Code', monospace;
  font-size: 13px;
  line-height: 1.6;
  color: #e2e8f0;
  overflow-x: auto;
  white-space: pre-wrap;
  word-break: break-all;
}

/* ==================== 输入卡片 ==================== */
.input-card {
  background: #fff;
  border: 1px solid #eef0f4;
  border-radius: 12px;
  padding: 24px;
  box-shadow: 0 1px 3px rgba(0, 0, 0, 0.03);
}

.input-card-header {
  display: flex;
  align-items: baseline;
  justify-content: space-between;
  margin-bottom: 16px;
}

.card-title {
  font-size: 15px;
  font-weight: 650;
  color: #1a1d26;
  margin: 0;
}

.input-hint {
  font-size: 12px;
  color: #949aab;
}

.file-input {
  width: 100%;
  border: 1.5px solid #e5e7ed;
  border-radius: 10px;
  padding: 14px 16px;
  font-size: 13.5px;
  font-family: 'JetBrains Mono', 'Fira Code', monospace;
  line-height: 1.7;
  resize: vertical;
  background: #fafbfc;
  color: #1a1d26;
  transition: all 0.15s ease;
  box-sizing: border-box;
}

.file-input:focus {
  outline: none;
  border-color: #9560bf;
  background: #fff;
  box-shadow: 0 0 0 3px rgba(96, 47, 136, 0.08);
}

.file-input::placeholder {
  color: #b0b7c3;
}

/* ==================== 预览区 ==================== */
.preview-section {
  margin-top: 18px;
  border: 1px solid #eef0f4;
  border-radius: 10px;
  overflow: hidden;
}

.preview-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 14px;
  background: #f8f9fb;
  font-size: 12.5px;
  font-weight: 550;
  color: #5f6575;
  border-bottom: 1px solid #eef0f4;
}

.preview-count {
  font-size: 11.5px;
  color: #949aab;
  font-weight: 450;
}

.preview-table {
  font-size: 13px;
  max-height: 300px;
  overflow-y: auto;
}

.preview-row {
  display: grid;
  grid-template-columns: 1fr 1fr 80px;
  gap: 12px;
  padding: 9px 14px;
  border-bottom: 1px solid #f8f9fb;
}

.preview-row:last-child {
  border-bottom: none;
}

.preview-row-header {
  background: #fafbfc;
  font-size: 11.5px;
  font-weight: 600;
  color: #949aab;
  text-transform: uppercase;
  letter-spacing: 0.3px;
}

.preview-col.orig {
  color: #5f6575;
  font-family: monospace;
  font-size: 12.5px;
}

.preview-col.name {
  color: #602f88;
  font-weight: 550;
  font-family: monospace;
  font-size: 12.5px;
}

.preview-col.ext {
  color: #949aab;
  font-family: monospace;
  font-size: 12.5px;
}

/* ==================== 操作按钮区 ==================== */
.action-bar {
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: 16px;
  margin-top: 20px;
  padding-top: 16px;
  border-top: 1px solid #f2f3f7;
  flex-wrap: wrap;
}

.existing-hint {
  font-size: 12.5px;
  color: #5f6575;
  margin-right: auto;
}

.action-buttons {
  display: flex;
  gap: 10px;
}

.btn-primary {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 2px;
  padding: 10px 24px;
  font-size: 14px;
  font-weight: 600;
  color: #fff;
  background: #602f88;
  border: none;
  border-radius: 8px;
  cursor: pointer;
  transition: all 0.15s ease;
  letter-spacing: -0.2px;
}

.btn-primary .btn-sub {
  font-size: 10px;
  font-weight: 450;
  opacity: 0.75;
  letter-spacing: 0.2px;
}

.btn-primary:hover:not(:disabled) {
  background: #7b3fb0;
  box-shadow: 0 2px 8px rgba(96, 47, 136, 0.25);
}

.btn-primary:disabled {
  background: #d0d5dd;
  cursor: not-allowed;
  color: #949aab;
}

.btn-secondary-lg {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 2px;
  padding: 10px 24px;
  font-size: 14px;
  font-weight: 550;
  color: #602f88;
  background: #f5f0fa;
  border: 1.5px solid #d4bde9;
  border-radius: 8px;
  cursor: pointer;
  transition: all 0.15s ease;
  letter-spacing: -0.2px;
}

.btn-secondary-lg .btn-sub {
  font-size: 10px;
  font-weight: 450;
  opacity: 0.7;
  letter-spacing: 0.2px;
}

.btn-secondary-lg:hover:not(:disabled) {
  background: #e8dbf5;
  border-color: #b68fd6;
}

.btn-secondary-lg:disabled {
  border-color: #e5e7ed;
  background: #f8f9fb;
  color: #b0b7c3;
  cursor: not-allowed;
}
</style>
